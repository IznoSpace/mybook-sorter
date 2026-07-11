# MyBook Sorter — safe rule-based hoard-drive organizer (PowerShell)

A PowerShell tool that tamed a 3.7TB "hoard drive" accumulated over years — 391 files and
project folders sorted in one pass, with zero data loss by design.

## The safety-first design

Three modes, always in this order:

| Mode | What it does |
|---|---|
| `-Plan` | Read-only scan. Classifies everything and writes a plan CSV — nothing moves. |
| `-Apply` | Executes the plan. **Every move is written to an undo log first.** Same-drive moves = instant renames. |
| `-Undo` | Replays the newest undo log in reverse — puts every file back exactly where it was. |

## Classification rules (precedence order)

1. **Sensitive-file quarantine** — keywords like `bitlocker`, `paycheck`, `ssn` route files to a
   review folder instead of general piles (found a BitLocker recovery key sitting loose — exactly
   why this rule exists)
2. Business keywords → business buckets (with per-brand routing)
3. Course / brand / billing keywords → their buckets
4. Extension rules → media / installers / WordPress zips
5. **No confident match → file stays put** and is listed for human review (the tool never
   relocates what it doesn't understand)

Other safety details: folders move **whole** (never scattered), duplicate detection by
name+size, collision-safe renaming, `-LiteralPath` everywhere (bracket-proof), and
already-organized areas are excluded by a never-touch list.

## Real-world result

First run: 391 items auto-filed (130 images, 128 business docs, 54 brand assets, courses,
installers…), 180 ambiguous items left in place for human judgment, 3 sensitive files
quarantined, 0 failures, fully reversible.

## Usage

```powershell
powershell -ExecutionPolicy Bypass -File .\Sort-MyBook.ps1 -Plan    # look first
powershell -ExecutionPolicy Bypass -File .\Sort-MyBook.ps1 -Apply   # then act
powershell -ExecutionPolicy Bypass -File .\Sort-MyBook.ps1 -Undo    # regret is reversible
```

Adapt `$ScopeDirs`, `$NeverTouch`, and the rule tables to your own drive before running.

## How it was built

Built by Rey Pichardo pairing with Claude (Anthropic). Shared as a portfolio piece — use at
your own risk, and always `-Plan` before `-Apply`.
