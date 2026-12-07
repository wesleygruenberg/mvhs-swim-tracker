# mvhs-swim-tracker

Google Sheets + Apps Script tools for Mountain View Swim Team management

## Meet assignments

Two meets are managed the same way: **Relay Assignments** (relay-only meet) and
**Standard Meet Assignments** (individual events + relays). Each has an events
config sheet, a swimmer assignment summary, a print sheet and entry cards.

### Who changes assignments

**Only these two menu items change who swims what**, and only on rows whose
`Lock` checkbox is clear:

- **Optimize Relay Assignments** / **Optimize Standard Meet Assignments**
- **Regenerate All …(Unlock All)**, which clears every lock first

A locked row is untouchable. Everything else — the re-evaluate items, the print
sheets, the entry cards — only reads assignments and rewrites derived columns.

### Editing by hand

Pick a swimmer from the dropdown in any `Leg` cell. The list is scoped to that
row's level and gender, and includes swimmers marked unavailable so you can
still enter one deliberately.

You can also **type a name that is not on the roster** ("Big Bird"). It is
accepted with no dialog, kept exactly as typed, and carried through to the
summary, print sheet and entry cards, flagged as a write-in with no seed time.
The rules are guidelines; nothing is silently deleted or refused.

### Re-evaluating after hand edits

Run **Swim Tools > Re-evaluate Standard Meet (no assignment changes)** or
**Re-evaluate Relay Meet (no assignment changes)**. This recomputes predicted
times, event loads, colours and violation notes, and rebuilds the summary,
print sheet and entry cards from whatever is currently on the sheet. It does not
move a single swimmer.

Leg cell colours show each swimmer's event load:

| Colour | Meaning |
| --- | --- |
| Neon pink | Entered while marked unavailable for this meet |
| Red | Varsity swimmer over the event limits, or entered twice in one event |
| Purple | JV swimmer over the event limits — JV limits are a guideline, so this is a warning rather than a rules violation |
| Orange | At the event cap |
| Yellow | One event under the cap |
| Green | One or two events |

Both print sheets end with a **VIOLATIONS** block listing every swimmer needing
attention, and a **NOT SWIMMING** block listing every active, available swimmer
who is not entered in anything. The NOT SWIMMING list also appears at the bottom
of the assignments sheet itself, below a blank spacer row.

### JV distances

JV swims shorter distances in two events: **100 IM** instead of 200 IM, and
**50 Fly** instead of 100 Fly. These are separate event rows with their own
names, so they show up correctly on the assignments sheet, the summary, the
print sheet and the entry cards. JV has no 500 Free and no 400 Free Relay.

If your `Standard Meet Events` sheet was set up before this change, run
**Swim Tools > Sync Standard Meet Entry Counts (from template)**. It renames the
JV rows, fixes their seed-time lookup, and renumbers the matching assignment
rows so existing locks survive.

## Swimmer name changes

Edit the swimmer's `Name` cell on the `Swimmers` tab. Single-cell spelling
changes are propagated by `Swimmer ID` without re-optimizing or changing
finalized relay assignments, locks, IDs, or times. Relay dropdowns and ID-backed
views are refreshed automatically.

After the rename, run **Swim Tools > Re-evaluate Relay Meet (no assignment
changes)** to rebuild the relay swimmer summary, printable relay assignment
sheet, and relay entry-card document. Historical name-only records with
duplicate-name ambiguity are reported instead of being changed blindly.

To create printer-ready files, run **Swim Tools > Generate Relay PDFs (Letter)**.
This refreshes the current names, creates a landscape Letter assignments PDF and
a portrait Letter relay entry-cards PDF, and saves both files in Google Drive
without re-optimizing relay assignments.

## Tests

Apps Script has no local test runner, so the load/violation/colour rules — the
part easiest to get quietly wrong — are checked against the real `.gs` sources
in a Node vm:

```
node host-sheet/test/evaluation.test.js .
```
