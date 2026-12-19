# Lead Assignment Engine — how to use it

Everything runs inside your browser. Nothing you upload leaves the machine.

## Files in this folder

- **index.html** — the tool. One file, no build step, no server needed.
- **tests.html** — the acceptance test suite. Open it after any change to `index.html`.
- **lead_engine.py** — the original Python engine, kept as the parity baseline.
- **CLAUDE_CODE_PROMPT_WEB.md** — the build spec.

---

## Try it locally first (no deploying yet)

1. Double-click **index.html**. It opens in your default browser.
2. **Setup panel** — upload once:
   - Power ranking (`Rep_Performance…Outside.xlsx`)
   - 60-day Sales Efficiency (`Sales_Efficiency….xlsx`)
   - Rep phone list (`Copy_of_Rep_Phone_List.xlsx`)
3. Chip on the top-right turns green: "reference data: loaded". Setup panel collapses.
4. Every shift after that:
   - Pick **market** — DC Metro, Hampton Roads, or Richmond
   - Pick **AM / PM / EVE / Tomorrow AM**
   - Drop this shift's lead sheet (SAP Resource Planning export)
   - For PM: also drop the AM board. For EVE: drop AM then PM, most recent last.
   - Check off the **field reps** working today
   - Check off the **bath crew** (Kappa) if bath leads are on the sheet
   - Hit **Run assignment**
5. Review the board on-screen — field board on top, **bath board** below if applicable — click **Download .xlsx** for the file you forward.

Everything cached on your laptop stays on your laptop — same story on your phone.

### All-markets mode (one page)

Pick **All markets** in the market row to run the whole shift at once. Every market's leads are assigned against that market's own crew (DC leads → Beta/Delta, Hampton Roads → Gamma-VAB, Richmond → Gamma-RVA), bath leads across all markets fill from one shared Kappa pool (never double-booked), and everything lands on **one board with a Market column** — same for the downloaded .xlsx. Rep checklists for all three markets show at once, grouped by market. You can load any market's saved preset from the dropdown; to save a preset, switch to that single market first.

### Saved boards

After a run, click **Save board** (next to Download). The finished board is stored in your browser — it survives closing the tab. A **Saved boards** panel lists the last 14 (one slot per day/slot/market — re-saving the same shift replaces it). From the list you can:

- **View** — bring the board back on screen, exactly as assigned
- **Download** — rebuild the same .xlsx, even days later
- **Chain from this** — use it as the prior board for drive chaining
- **Delete** — remove it

**Building tomorrow's morning tonight:** pick the **Tomorrow AM** slot. It behaves exactly like AM (everyone starts from home, no prior board needed) but files under **tomorrow's date** — run it on 7/27 and it saves and downloads as **7/28 AM**. When you run the real AM tomorrow morning, it lands in that same slot and updates the board you pre-built instead of creating a duplicate. Today's own AM board is untouched.

**The big time-saver:** for PM and EVE you no longer need to re-upload the AM file. Pick the saved AM board from the **"…or chain from a saved board"** dropdown next to the prior-board box. For EVE, pick AM first, then PM — the most recent pick wins, same as file uploads. Saved boards live only in that browser (they're not in the settings backup), so save the .xlsx too if you need a permanent copy.

### What the market picker does

The **Team** column on your power ranking assigns every rep to one of five teams:
`Beta` and `Delta` are DC Metro, `Gamma-VAB` is Hampton Roads, `Gamma-RVA` is Richmond, `Kappa` is the bath crew.

If the ranking file's Team column is out of date for someone, the app ships built-in team corrections that quietly win over the file (currently: Sugy Yi and Chukwudubem Okafor → Delta). Tell the maintainer when a rep changes teams and it'll be added here.

The same goes for name spellings: built-in aliases fold variant spellings of the same rep into one (e.g. **Timothy Waters = Tim Waters**, added 2026-11-28 after he showed up twice). Aliases apply to files you've **already uploaded** — no re-upload needed. If a rep ever shows up twice, it's two spellings of their name across files: tell the maintainer, or add your own alias under Setup → Name aliases.

When you pick a market:
- Only leads in that market's Market column are considered
- The field-roster checklist shows only that market's reps, grouped by team in sales-schedule order (all Beta reps A→Z, then all Delta reps A→Z) so you can check off who's on schedule straight down the sheet
- Kappa reps never appear as field candidates in any market
- Roster presets are per-market
- **Select all** checks every rep shown (bath crew included) — fastest way to match the schedule is Select all, then uncheck whoever's off; **Clear** unchecks everyone

### How bath leads flow

Any lead with a bath component — pure `BATHSYSTEM` **or a bath combo** like `COMBO_BATH_WIN_DOR` — comes off the field board automatically and lands on a separate **Bath Board** section:

1. **Kappa first, DC Metro only** — DC Metro bath leads fill from your checked Kappa reps. Kappa never runs Hampton Roads or Richmond baths (rule 2026-11-19): those markets' bath leads go straight to step 2, and a Kappa rep checked on a non-DC run is surfaced in a warning, not assigned.
2. **Field overflow** — if there are more bath leads than Kappa can cover, the extras go to reps who ended up on the field bench, ranked by their **bath** score. Only bench reps whose training includes **BATH** qualify (see *Component training* below). Those overflow reps disappear from the field bench so nobody's double-booked.
3. Overflow rows are highlighted yellow with an "OVERFLOW" flag — clear at a glance which reps came from field.
4. **Bath rows have the same Pin dropdown as field rows** — Kappa crew listed first, then field reps. Pick a rep, hit Re-run, and the lead is theirs (flagged `PINNED by hand`); the rest of the bath board re-optimizes around the pin. Pinning a field rep onto a bath lead is allowed and flagged as an overflow pin — and that rep comes **off the field bench**, same as any assignment. (The reverse holds too: a Kappa rep pinned onto a field lead leaves the bath bench and the shared Kappa pool.)

If bath volume routinely pulls reps off the field board, the summary line calls it out.

### Component training (who can run what)

Every assignment checks the rep's **training** against the lead's components — a rep is only put on a lead they're certified to run, and a combo lead needs **every** component covered (added 2026-11-05):

| Spec | Means |
|---|---|
| `W` / `D` / `G` / `S` / `R` | windows / doors / gutters / siding / roofing |
| `& BATH` | may also run bath leads (incl. bath overflow from the bench) |
| `ALL` | every field product — bath still needs an explicit `& BATH` |
| `ANY` (or no entry) | no limit — assigned like before this rule existed |

- The manager's training sheet ships **inside the app**, so it applies on every browser automatically.
- Each field roster row shows a dashed **training chip** — change it there, or in **Setup → Training edits** for bulk changes. Your edits win over the built-in sheet and survive updates.
- Kappa (bath crew) reps have no entry — they run the bath board as always.
- **Pins beat training**: pin anyone you want, the row just gets a `PIN OVERRIDE: not trained for …` flag.
- If nobody on the roster is trained for a lead, it stays unfilled with the reason spelled out (`UNFILLED — nobody on this roster is trained for Siding`).

The **bath bench** under the bath board uses the same format as the field bench — one row per unused Kappa rep showing where they're starting from (home in the morning, their last lead's city when chaining PM/EVE from a prior board) and their 60-day volume. The downloaded .xlsx carries the same block. The bench shows **even on days with zero bath leads** — a checked bath crew never silently disappears from the board (fix 2026-11-25) — and a "bath bench" count appears in the summary chips.

---

## Deploy so you can bookmark a URL

Cloudflare Pages is the fewest-steps option. If you already have a GitHub account, GitHub Pages works too — instructions for both below.

### Option A — Cloudflare Pages (recommended)

1. Go to **https://pages.cloudflare.com** and click **Sign up** (free — no credit card).
2. Once you're in, click **Create a project** → **Upload assets**.
3. Give the project a name (e.g. `mod-leads`). The URL will end up as `mod-leads.pages.dev`.
4. Drag **index.html** and **tests.html** into the drop zone. Click **Deploy site**.
5. Wait ~30 seconds. Cloudflare shows a URL like `https://mod-leads.pages.dev`.
6. Open that URL on your laptop and your phone. Bookmark it on both.

**To update it later:** on the Cloudflare project page → **Create deployment** → drag the new `index.html` in → **Deploy**. The URL stays the same.

### Option B — GitHub Pages

1. Sign in to **https://github.com** (or make a free account).
2. Click **+** (top-right) → **New repository**. Name it `mod-leads`. Tick **Public**. Click **Create**.
3. On the new empty repo, click **uploading an existing file** (the link in the middle of the page). Drag `index.html` and `tests.html` in. Click **Commit changes**.
4. Click **Settings** (top of the repo) → **Pages** (left sidebar). Under **Branch**, pick `main` and `/ (root)`. Click **Save**.
5. Wait one minute, refresh. The green box at the top gives you a URL like `https://YOURNAME.github.io/mod-leads/`. Bookmark it.

**To update it later:** open the repo → click on `index.html` → the pencil icon → paste in the new contents → **Commit changes**. Live URL updates in about a minute.

### Option C — no hosting at all

If you don't want to deploy anything: put `index.html` on your desktop and double-click it. It works. Downside: the "look up city coordinates" button uses the internet, and some browsers block that from a local file — you can still type coordinates in by hand.

---

## Back up your settings

The **Back up settings** button downloads a small JSON file with every custom geocode, alias, home override, product mapping, and roster preset you've saved. Do this every couple of weeks.

To move to a new device or restore after clearing your browser: click **Restore settings** and pick that JSON file. Then re-upload the three reference spreadsheets (those aren't in the JSON — they change every week anyway).

---

## Call-center abbreviations the parser knows

These show up in the Notes field from the call center. The counting ones feed the Opportunity column and tiering; the descriptive ones are deliberately ignored:

| Abbreviation | Means | Effect on parsing |
|---|---|---|
| `ED`, `1-ED`, `2 ed` | entry door | counts as front/entry door(s) — one entry door makes the lead at least MEDIUM. A bare `ED` with no number counts as **1 door** (and never pins a rep named Ed) |
| `FE`, `1-FE` | front entry door | counts as front/entry door(s), same tier rule |
| `SED`, `side entry door` | side entry door | counts as front/entry door(s), same tier rule as ED/FE; bare `sed` counts 1 |
| `SD`, `2-SD` | storm door | counts as storm door(s); bare `sd` counts 1 |
| `thirty windows`, `twenty-five windows`, `a dozen windows` | spelled-out counts | word numbers count like digits — up to forty, including "two dozen" (24). "often" never reads as "ten" |
| `SGD` | sliding glass door | counts as sliding door(s); bare `sgd` counts 1 |
| `french`, `2 french doors` | french door | counts as door(s); bare `french` counts 1 — but "french windows" stays a window |
| `DHW`, `DH`, `6 dhw`, `15dh` | double hung window | counts as windows ("15dh" = 15, glued or spaced); needs a number. "15 double hung" without the word "windows" counts too |
| `SFH` | single family home | none (property type) |
| `HOA` | homeowners association | none |
| `SO` | single owner | none |
| `WIS` | walk in shower | none — bath routing goes by the Product code, not notes |
| `one legger` | only one household member will be home | none |
| `double hung` / `single hung` | window type | none by itself — "2 double hung windows" still counts 2 |
| `4picture windows`, `8windows` | glued counts | numbers glued to the next word still count — "996 4picture windows" reads as **4** (the stray 996 is ignored). Ordinals never count: "2nd floor windows" is not 2 windows |
| `7 windows and FED` | mixed products | each number sticks to its own product — this reads **7 windows + 1 door**, never 7 doors. Same in reverse: "3 doors and windows" is 3 doors, not 3 windows |

If the call center starts using a new abbreviation, tell me what it means and I'll teach the parser.

## Late pickup? Add a lead by hand

Under the lead-sheet box there's a **+ Add a lead by hand (late pickup)** button. Fill in customer, city, market, product, and notes — the notes are parsed exactly like the sheet's notes (abbreviations, tier rules, rep-name pins all apply), and a bath product routes to the Kappa board. The moment you add it the board re-runs and the lead competes for a rep like any other; its row is flagged `ADDED BY HAND — late pickup` and it comes along in the downloaded .xlsx and saved boards. The panel lists what you've added with a **Remove** button (removing re-runs the board too). Works even with no sheet uploaded yet, and hand-added leads clear out when you load the next shift's sheet.

## Editing the Opportunity by hand

The **Opportunity** column on the board is an editable box. It starts with what the parser read from the lead sheet; type what the job really is — `8W 2D 1 siding`, `2 fed and a roof`, `3-5 windows`. The Tier cell previews live as you type, and the moment you press Enter or click away **the board recategorizes and reassigns itself automatically** — no Re-run click needed. The tier recalculates from your text (all the usual rules apply: siding → BIG, ranges, storm-doors-only → SMALL…), and the lead competes in its new tier's pass, so the rep pick can change accordingly. Edited rows show a bold blue box and an `Opportunity edited by hand` note in the flags, which also lands in the downloaded .xlsx. Clearing the box back to the original (or empty) removes the edit; edits reset when you load a new lead sheet.

## Rep names in the notes

**If a rep's name appears in a lead's notes, that rep gets the lead.** They're pinned before the optimizer runs and pulled from the pool, so nobody else can take it. Works with or without an instruction:

- `"Send Stephen Bryan"` / `"Frank Hill to run lead"` — explicit, strongest signal
- `"cust asked for titus smith"` / `"szczepanik knows this street"` — a plain mention counts too

Every pin that came from a bare mention (no "send"/"give"/"to run") is flagged on the row — `PINNED — "titus" appears in the notes` — and all of them are listed in a **"Pinned because a rep name is in the notes — check these"** notice above the board, so they're easy to scan and override with the Pin dropdown.

Guards, so this doesn't misfire on ordinary notes:

| Note | Result |
|---|---|
| `"customer will be home"` | no pin — first names that are everyday words (Will, Mark, Brown, Hill…) need the full name or an instruction |
| `"wants brown siding"` | no pin, same reason |
| `"do not send Titus"` / `"anyone other than Titus Smith"` | no pin — negative context |
| `"Titus ran this last year"` | no pin — past tense |
| anything after `pre-cust` | no pin — that's prior-customer history |
| lead for customer **Colin** Gillespie, rep **Colin** Kelly | no pin — the customer's own name never pins |
| `"james is the contact"` with two Jameses on the roster | no pin — ambiguous |

**Already-issued leads stay with their rep** (rule 2026-12-12). If a lead arrives with a real rep's name already in the **Service Provider** column, it was issued before this run — the board pins it to that rep (`PINNED — already issued to …`) instead of handing it to someone else, and lists them in an **"Already issued on the lead sheet"** notice. The rep doesn't have to be checked on today's roster (the row is flagged when they're not), aliases apply (`Bradley Griffin` lands on Bradley Griffen), and your own hand pin on the row still wins. Placeholders and names the app doesn't know never pin — those rows get assigned normally with a flag saying the sheet's name didn't match a rep. Status rules still come first: a cancelled/open/unconfirmed lead is skipped no matter who the sheet says has it.

**Window ranges set a tier floor** (they can raise a lead's tier, never lower it):

| Notes say | Tier floor |
|---|---|
| `3-5 windows` (also "3 to 5") | **BIG** |
| `3-4 windows` | MEDIUM |
| `2-5 windows` | MEDIUM |
| any other range (`6-8`, `2-3`, …) | no floor — tiers by the max count as before |

Time-of-day ranges like "arrive 3-5pm" are recognized as times and ignored.

**Unconfirmed leads are never issued.** A lead whose Status is `Unconfirmed` (also `Not Confirmed` / `unconf`) is skipped like an Open lead — it comes off the board entirely and shows in the skip counts as "unconfirmed".

**Cancelled leads are never issued** (rule 2026-12-12). A lead whose Status mentions cancel in any spelling — `Canceled`, `Cancelled`, `Cancel - reschedule`, `Pending Cancel` — comes off the board entirely (bath leads included) and shows in the skip counts as "cancelled", alongside the long-standing Service Provider = James Dunn cancel marker.

**7 or more openings = BIG** (rule 2026-12-18). Windows and doors count together: 7 windows, 6W 1D, and 8W 1D are all BIG leads. Six openings or fewer follows the older ladder — 5–6 windows is MEDIUM, fewer is SMALL unless a door rule lifts it. BIG also still comes from siding, 3+ component combos, 3+ doors, or 5+ windows paired with 2+ doors — and the explicit "3-5 windows" range still floors at BIG per the range rule above.

**Any roof is at least MEDIUM** (rule 2026-12-18). A roof anywhere on the job — the product code or just a mention in the notes ("1 roof 1 gutt" on a gutters lead) — floors the tier at MEDIUM. It's a floor, not a cap: a roof lead that qualifies as BIG some other way stays BIG.

**Close rate is a secondary assignment weight** (rule 2026-12-18). 60-day volume stays the heavy weight, but when two reps' volumes are fairly close, close rate breaks the tie: the rep's close % from the 2-week product report and from the 60-day report are each compared against the best among that day's available reps, averaged, and added to the score at 30% of the volume weight. A big close-rate edge can win a near-tie in volume; it can never outvote a real volume gap.

A close rate only counts when it's built on enough leads to mean something: each report's close % enters the blend only for reps **at or above the roster median of leads run on that report** (issued leads for the 60-day, total product leads for the 2-week). A rep who closed 45% on just 20 issued leads doesn't get that 45% counted — and can never jump a rep who closed 40% on 60 leads because of it. Reps below the bar (or missing a report) score the pool average on the missing piece, so an unproven close rate neither helps nor hurts them.

**Storm doors alone are always SMALL.** If storm doors are the only product in the notes — any count, no windows, no other door types, no siding/roof/gutter, and not a combo product code — the lead tiers SMALL regardless of how many ("3 storm doors" used to tier BIG). Anything else on the job voids this and normal rules apply.

## When something new shows up

- **New city** — the app catches it and shows a small form row for each unknown city (with its state). Two ways to get coordinates:
  - **Google Maps ↗** — opens Google Maps searched to that city in a new tab. Right-click the exact spot → **"What's here?"** → click the lat/long card at the bottom (that copies it) → paste into the box on the form. It auto-splits into latitude and longitude. You can also paste a whole Google Maps URL — it pulls the coordinates out.
  - **Auto-lookup** — fills them from OpenStreetMap; verify against Google Maps before saving.
  Click **Save**. Coordinates persist forever, keyed by `city|state`, so Mechanicsville, VA and Mechanicsville, MD stay distinct. If the app doesn't already know the state, it asks for a 2-letter code so it saves under the right key.
- **New product code** — the row still runs, scored as Windows, and gets flagged as unknown. In Setup → **Product mappings**, add e.g. `COMBO_SID_WIN_GUT` → `Siding, Windows, Gutters`. Bath is now a valid component too — combos like `COMBO_BATH_WIN_DOR` are scored on Bath + Windows + Doors.
- **City spelled wrong on the lead sheet** — when the typo shows up in the "Cities with no coordinates" box, use the **fix spelling** dropdown on that row and pick the real city. From then on that spelling is corrected automatically: the board and the .xlsx show the right city, the drive time works, and the Assignment Flag notes `city spelling corrected from "Balitmore"` so nothing is hidden. Manage them anytime in Setup → **City spelling fixes** (add one directly there too, e.g. `balitmore|md` → Baltimore, MD). Don't use this for a genuinely new town — give that one coordinates instead.
- **New rep (hired)** — Setup → **Manage reps** → type their name, pick their team (Beta/Delta = DC Metro, Gamma-VAB = Hampton Roads, Gamma-RVA = Richmond, Kappa = bath crew), enter their home as `city|state`, click **Add rep**. They appear in their market's roster immediately and score off the team average (or their 60-day numbers) until the power ranking catches up — once they show up in a re-uploaded ranking file, the real data takes over automatically and you can delete the manual entry.
- **Rep left the company** — Setup → **Manage reps** → pick them under "Hide rep". They disappear from every roster and saved preset instantly, even while old reference files still list them. Restorable anytime (also handy for leaves of absence).
- **Rep on the ranking but not the phone list** — Setup → **Home overrides** still covers that: give them a home as `city|state` (e.g. `crofton|md`) and they appear.
- **Rep name spelled wrong on prior board** — Setup → **Name aliases**, e.g. `frank hill` → `franklin hill`.
- **New market or team** — the market picker is fixed at three (DC Metro / Hampton Roads / Richmond). If Thompson Creek adds a fourth, tell me and I'll edit `TEAMS_BY_MARKET` in the engine.
- **BIG floor feels wrong for a market** — Setup → **Per-market BIG floor**. Default is $5,000 for every market; override per market. **A big lead never goes unfilled over the floor** (rule 2026-11-28): reps who clear it are still taken first, but when nobody free does, the floor lifts and the lead goes to the next best trained rep — flagged **FLOOR OVERRIDE** on the row, counted in the summary chips, and listed in a warning box so you can swap by hand if you disagree. Big leads get covered ahead of smaller ones when the roster is thin. Training still gates: an untrained rep is never a rescue.
- **Drive times never block an assignment.** Every lead gets a rep as long as one is free in that market — drive only nudges the scoring toward closer reps. Long drives (75+ min) are flagged in yellow so you can override by hand; unknown cities are assigned too, with "drive unknown" flagged until you add coordinates. Reps always stay inside their own market (a Richmond rep only ever runs Richmond leads).
- **Wrong-state city warning** — if a lead says Norfolk, MD (typo), the app falls back to Norfolk, VA (the real one) and flags the row so you can verify. Silent wrong-state matches are the failure mode we're avoiding.

---

## Verify a change didn't break anything

Open `tests.html` on the deployed URL (e.g. `https://YOUR-USERNAME.github.io/mod-leads/tests.html`). All 196 tests should be green. If any go red, don't ship that version.

Also: run the same historical shift through both the app and `lead_engine.py` and diff the boards. If they differ, `lead_engine.py` wins — it's the parity baseline.
