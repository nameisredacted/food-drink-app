# eat + drink — working notes

Single-file web app for a personal food/drink list. `index.html` is the whole app;
`version.txt` is what the running copy polls to know a new build exists.

## Where things live

| Thing | Path |
|---|---|
| App source | `index.html` (one file: markup, CSS, JS) |
| Build stamp | `version.txt`, and `APP_VERSION` near the top of the script |
| Repo on the Mac | `~/Desktop/Invisible Hand/WIP/eat + drink/food-drink-app` |
| Live site | https://nameisredacted.github.io/food-drink-app/ (GitHub Pages, `main`) |
| Workbook | OneDrive `the list/Food + Drink/Claude/Food + Drink.xlsx` |
| Old workbooks | `…/Food + Drink/Claude/archive/` (per-region, `to eat.xlsx`, old dashboard) |
| Tests | `tests/smoke.mjs` (jsdom, no network, no OneDrive) |

## Data model

`Food + Drink.xlsx`, table **FoodDrinkTable** on sheet **Food + Drink**:

`Name | Category | Location | To Order | Rating | Notes | Has Menu Detail | Address | Lat | Lng | Geo Precision | Chain | Closed | Hours | Place ID | Checked`

`Hours` (14th, added through Graph by the app the first time hours are looked up) holds
OpenStreetMap `opening_hours` text. See *Excel asleep, nearest, hours (2026.11.12-1)*.
`Place ID` (15th) and `Checked` (16th) are added the same way by the first *Check with Google*
run: Google's place ID, and `checked YYYY-MM-DD` — the day this app last asked Google about the
row (text on purpose: a bare date would be turned into a serial number by Excel). See
*Google Maps (2026.11.12-5)*.

**Never widen a table's `ref` in openpyxl without adding the matching `tableColumn`
entries.** Setting `ws.tables['FoodDrinkTable'].ref` to `A1:M…` while `xl/tables/table1.xml`
still declares `<tableColumns count="11">` produces a file Excel opens but the Graph API
refuses outright:

    501 {"code":"FileCorruptTryRepair" … "code":"unsupportedWorkbook",
    "message":"The workbook contains unsupported features or exceeds the size limit."}

That is what broke the app on 2026-09-08. The fix is to patch `xl/tables/table1.xml`
in the zip — bump `count` and append `<tableColumn id="12" name="Chain"/>` and
`<tableColumn id="13" name="Closed"/>` — not to restore a backup. openpyxl does not
maintain `tableColumn` entries for you, and its own `Table` object will not add them when
`ref` changes. After any structural edit, check that the table's ref, its `tableColumns
count`, the number of `tableColumn` elements and the sheet's `dimension` all agree, and
that every column has a non-empty, unique name.

The workbook now carries all 13 columns — `Chain` (12th) and `Closed` (13th) were written
into it directly on 2026-09-07, so neither is added lazily any more.

- `Chain` is the 12th column and may be **absent** in an older copy of the workbook.
  `mainWidth` is read from the first row on load; `objToRow()` pads/truncates to it, so
  an 11-column sheet keeps working. `ensureChainColumn()` adds the column via Graph
  the first time a chain is marked.
- Table **MenuDetailsTable** on sheet **Menu Details**: `Venue | Location | Vendor | Section | Item`.
  It is a flat log of what has been ordered.

**Venue identity is name + location** (`vKey`, `venueKey`, `normTxt`). Names repeat —
28 of them, 11 within the same location — so nothing may key on name alone. `resolveVenue()`
returns null rather than guessing.

Auth: MSAL (`MSAL_CLIENT_ID`), Graph Excel table API, redirect URI is the Pages URL.

## Conventions

- Bump `APP_VERSION` **and** `version.txt` together in every change; the app compares them
  and offers a reload.
- Commit message: `2026.09.06-N: what changed`.
- **Pushing**: Terminal on this Mac can only be granted click-only access, and the cloud
  sandbox's git proxy will not issue credentials for this repo, so pushes go through
  **GitHub Desktop** (Repository ▸ Fetch, type the summary, Commit, Push). `.DS_Store` is
  tracked but should be left unchecked in commits.
- Editing from a Cowork session: with the folder connected, edit `index.html` in place
  through `device_bash` (no staging round-trip, so none of the cached-bytes trouble below),
  then push from GitHub Desktop.
- `git commit` from `device_bash` fails with *Author identity unknown* — the mounted shell
  is a sandbox user with no git config. Do not set one on the Mac: pass the identity for
  the one command instead (`GIT_AUTHOR_NAME`/`GIT_AUTHOR_EMAIL`/`GIT_COMMITTER_*`, matching
  what `git log --format='%an <%ae>'` shows). `git push` from that shell has no credentials
  either (*could not read Username*), as below.
- **Pushing from a Cowork session now works end to end** (2026-09-07): ask for delete
  permission on the repo folder (`device_request_delete_permission`) so git can clear its own
  locks, `git commit` in the mounted repo, then drive **GitHub Desktop** with computer use —
  `computer_resolve_access` / `computer_request_access` for `com.github.GitHubClient`, then
  Fetch origin and press the toolbar **Push origin** button. The in-page Push button does not
  always take a background press; the toolbar one does. The cloud sandbox's git proxy still
  refuses credentials for this repo (`not in this session's authorized repository set`), so
  the sandbox cannot push directly.
- **Git from `device_bash` leaves stale locks.** The shell cannot unlink, so every git
  command leaves `.git/index.lock`, `.git/HEAD.lock` and `tmp_obj_*` files behind, and a
  stale `index.lock` blocks GitHub Desktop. Ask for delete permission on the repo folder
  once per session (`device_request_delete_permission`), and clear the locks after the
  last git command.

## UI decisions worth keeping

- The **ordered** sheet lists nothing until something is typed; `#logSheet` has a
  `min-height` so an empty list does not collapse the sheet into a strip.
- Placeholders are lowercase (`search…`, `where`, `what`) with `autocapitalize="none"`.
- Suggestions on `where` / `what` / `location` / `cuisine` are `typedOnly` — nothing on focus.
- One copy line only, beside the `+`: `nothing called X yet — add it?` /
  `X is already on the list in SF, Palo Alto` / (with a location typed)
  `X in SF is already on the list — this just adds what is new`. No quotes around names.
  It refreshes deferred (`setTimeout(…, 0)`) because the autocomplete completes the word
  in its own `input` handler.
- The `+` is an inline-block SVG (crossbar at the box centre), `vertical-align: middle`,
  margins zeroed — `.bulklink` brings a `margin-top` that otherwise drops it off the line.
- Venue ordered page: add fields stay behind `+ add items`.
- Sheets are dismissed with the `×`; panels have no cancel buttons.
- The **closed label is not a list decoration** — it renders wherever a place's name is
  shown (list, detail heading, ordered-page title, global-log heading) through `closedTag(v)`.
- **The page re-reads when it comes back to the foreground** (2026.09.20-1). `loadAll()`
  otherwise runs only at start-up and after this device's own writes, so a phone left in
  the app switcher or a desktop tab left open keeps showing rows read hours ago and never
  sees the other device's edits. `refreshIfStale()` fires on `visibilitychange`, `pageshow`
  and `focus`, and re-reads when the last load is more than 20s old. It skips while any
  `.sheet.open` is up — a sheet holds the row it was opened with — and swallows failures,
  since offline or an expired token should leave what is on screen alone.
  Note for tests: jsdom reports an unrendered document as `hidden`, so the smoke suite
  defines `visibilityState`/`hidden` before dispatching.
- The **primary search bar has no dropdown** (removed 2026.09.07-1). The list below it
  already filters live and shows the whole result set; the box only ever showed a top-8
  slice of the same thing. Enter dismisses the keyboard, Escape clears the box. The
  `typedOnly` autocompletes on the form and `+` panel fields are unrelated and stay.

## Bugs found in review (fixed 2026.09.06-20) — worth not reintroducing

- `saveForm` called `closeForm()` (which nulls `editingVenue`) **before** the save branch
  read it, so every edit fell through to the add branch and wrote a **second row**. This is
  the most likely source of the duplicate rows in the workbook. Capture the venue first.
- The same handler rebuilt the record literally and omitted `chain`, blanking the flag on
  save. Any literal record must list every column in `COLS`.
- The global log opened a venue by name, which is the wrong branch for a chain. It now
  carries the log row's index and opens the branch that row resolved to.
- `markChains` called `resolveVenue()` (a full `loadAll`) per row. PATCH does not shift row
  indexes, so one read per pass is enough — the 43-row backfill was 43 full table reads.

## Duplicate rows — prevention and the 2026-09-07 cleanup

The workbook held 19 duplicate rows. All were removed on 2026-09-07; backup at
`archive/Food + Drink (pre-dedupe 20260907-021050).xlsx`. Two kinds:

- **11 same name + same location** (Cinderella, Dumpling Home, Ensarro, Fiestabowls,
  Frank Grizzly's, Grand Opening, Sofiya, Studio Estepan, Taqueria Los Mayas, Z&Y,
  Zona Rosa) — the pre-`-20` edit bug. The newer row sat at the end of the table and
  differed only by a refined `To Order` ("agua fresca" -> "agua fresca mango").
- **8 same name + identical street address, one filed under `Multiple Locations`**
  (Ariscault, Chuy's Fiestas, Cinderella, Ensarro, Fentons, Outta Sight Pizza, Tartine,
  Yonsei) — the fake-location problem the data check's **Fix chain rows** button targets.

Merge rule used, same as the app's: lowest row kept, first non-empty field wins,
`To Order` unioned with a shorter entry absorbed by a longer one.

Guards in `saveForm` (2026.09.07-1) so neither kind can come back:

- the **add** branch re-reads and looks for the name+location before writing. If it is
  already there it offers to update that row (typed values win, blanks keep what the row
  had) instead of appending a twin; a closed row is refused outright.
- the **edit** branch refuses a rename that would land on another row's name+location.

Note a duplicate pair used to be self-perpetuating: two field-identical rows make
`matchVenue()` return null, `resolveVenue()` throws the ambiguity error, the edit fails,
and the obvious next move is to add the place again.

Four same-name groups were **left alone** — no matching address to prove they are one
venue, so each is either one chain row or per-branch rows and needs a call:
Andytown Coffee Roasters (Local Chain + SF), Boudin Bakery (Millbrae + SF + Multiple
Locations), Matcha Cafe Maiko (SF + Multiple Locations), Philz Coffee (Local Chain + SF).

The live workbook is now **13 columns**: `Chain` and `Closed` were written into it on
2026-09-07 rather than waiting for the app to add them lazily. `Chain` is still empty —
nothing has been marked as a chain yet.

## Closed places (2026.09.06-21)

`Closed` is the 13th column. Any non-empty value means closed ("closed Jun 2026" reads
better than an x, and shows on the detail sheet). Closed rows are **never deleted**:

- the list keeps them, name in `--bad` red with a CLOSED tag, sub-line muted red;
- the detail sheet shows everything but offers no rating, no To Order, no Edit, no Delete —
  only the ordered history and a `reopen this place` link;
- the venue's ordered page keeps its items but hides `+ add items` and the row removers;
- logging against a closed place is refused wherever it is attempted (ordered screen,
  location picker, the + panel), and the dice never picks one.

`mark as closed` / `reopen this place` on the detail sheet is the only mutation a closed
row accepts, and it is now the **only** way a row gets marked: the bulk **Mark closures**
button, `KNOWN_CLOSURES` and `knownClosureRows()` were removed in 2026.09.07-2. The sixteen
verified closures were written straight into the workbook instead, so the list they held is
in the data, not in the code.

The closed label follows the place **everywhere its name is shown** (2026.09.07-2) — the
list, the detail heading, the title of its ordered page, and the venue heading in the global
log — via one `closedTag(v)` helper. A record should never read as a live entry, whichever
screen it turns up on.

## Data check (repairs, each one-tap with a confirm)

`findDataIssues()` + the buttons in `#diagSheet`:

- **Repair menu flags** — `Has Menu Detail` that disagrees with the log.
- **Mark chains** — every row whose name exists in more than one location.
- **Merge duplicates** — same name+location twice: keeps the lowest row, first non-empty
  field wins, `To Order` is the union with a shorter entry absorbed by a longer one.
- **Fix chain rows** — rows filed under a made-up location (`Multiple Locations`,
  `Local Chain`, `National Chain`, `Chain`, `International Chain`): sets `Chain = x`,
  clears the location, and moves the logged items that pointed at the fake label.
- **Attach logged items** — log rows whose name matches exactly one venue but whose
  Location text is stale (mostly `North Bay, CA`).

## Closure sweep (started 2026-09-06)

Method: cross-match published closure round-ups against the workbook names first (cheap,
broad), then verify individual venues. All sixteen below are now **written into the
workbook's `Closed` column** (2026-09-07), so they carry their label in the app; the bulk
button that used to apply them is gone. Closed rows are never deleted:

| Row | Location | Rating | Evidence |
|---|---|---|---|
| Bellota | San Francisco | y | SF Chronicle; Yelp shows CLOSED; Absinthe Group took the space |
| The Wurst | Healdsburg | y | Healdsburg Tribune / Sonoma Magazine: closed, replacement named |
| Funky Elephant | Berkeley | - | Infatuation closings list, June 2026 |
| Bar Brucato | San Francisco | - | Infatuation + Eddie's List, June 2026 |
| Decant | San Francisco | - | Infatuation (DecantSF bottleshop, June 2026) |
| Super Mensch | San Francisco | - | Infatuation, June 2026 |
| Ama | San Francisco | - | Infatuation, May 2026 (Transamerica Pyramid) |
| Café Sebastian | San Francisco | - | Infatuation, May 2026 (Transamerica Pyramid) |
| Madlab | San Francisco | - | Infatuation, May 2026 (Transamerica Pyramid) |
| Oken | Oakland | - | Infatuation, May 2026 (Rockridge) |
| Gold Palm | Oakland | - | Infatuation, May 2026 |
| International Smoke | San Francisco | - | Infatuation, May 2026 |
| Casa Borinqueña | San Francisco | - | Eddie's List, Jan 2026 (Saluhall) |
| Tiger's Taproom | Oakland | - | Eddie's List, Mar 2026 |
| Del Popolo | San Francisco | - | Eddie's List, May 2026 — verify, name spelled "Del Poppolo" there |
| Hamburger Project | San Francisco | - | Eddie's List, May 2026 (Mission) |
| Noodle in a haystack | San Francisco | - | Eddie's List, June 2026 |

Verified still open: Spoonbar, Willi's Seafood, Elephant in the Room (Healdsburg);
Sociale, Pacific Cocktail Haven, Yank Sing (101 Spear), Osha Thai (4 Embarcadero Ctr),
PPQ Dungeness Island (5821 Geary — the Balboa St branch is the closed one) (SF);
Hang Ah, Bollywood Kitchen, Anna's Seafood, Arandas, El Coyote, Tokyo Central,
Centurión Lounge SEA.

Note: Amy's Drive Thru matched a closure list, but only the Rohnert Park branch closed and
the row is a Local Chain — do not retire it. No Sonoma County closure from the 2025 and
2026 round-ups matches any other row.

Still to sweep: the remaining rated-y rows, then Healdsburg, then the rest of SF.

**Monthly check, 2026-12-03** (round-ups ~Oct 28 – Dec 2: whatnow October / November closings,
Richmondside East Bay closures Nov 9 / 13 / 20 / 30, SF Standard closures, SFist, SF Chronicle
closures page, Infatuation SF closings). Marked closed in the `Closed` column (cells patched in
`sheet1.xml`, two new shared strings, nothing else changed; backup
`archive/Food + Drink (pre-closures 20261203).xlsx`):

| Row | Location | Closed | Evidence |
|---|---|---|---|
| Oenotri | Napa | closed Nov 2026 | whatnow Nov 2 / Nov roundup: permanent, last service Nov 14 (https://whatnow.com/san-francisco/restaurants/nearly-17-year-old-italian-restaurant-in-napa-to-close-its-doors-next-week/ ); OpenTable not bookable, cites Press Democrat |
| Studio Aurora | San Francisco (302 Valencia) | closed Oct 2026 | SF Standard Oct 23: last day Oct 24, owner focusing on Alimentari Aurora, new owners opening a different bar (https://sfstandard.com/2026/10/23/valencia-s-studio-aurora-saying-goodbye-pinsa-party-huge-wine-sale/ ) |

Not marked: Oh G Burger (only the Berkeley Solano Ave branch closed; the row is Montclair),
Bob's Donuts (the original Polk St shop closed; the row is Baker St), Top Dog (only Lakeshore
Oakland closed; the row is Durant, Berkeley), Cotogna (renovation), 13 Orphans (410 15th St shop
closed after Sep 2026, but the group says the business continues as pop-ups — left for the
user), Mourad (Infatuation lists the SoMa closure of Oct 2024; the row's address is 2031 Lombard
— unclear, left). The same day a removal from the travel workbook was made by mistake (wrong
workbook) and restored byte for byte.

**Monthly check, 2026-12-03, second run** (same day, wider source list: whatnow October / November
closings, Richmondside closures Oct 30 – Dec 1, Eater SF Dec 1, tablehopper Oct 11 – Nov 27, SFist
*This Week in Food* Oct 16 – Nov 20 and its closings tag, SF Standard closures tag, Mission Local,
Infatuation SF closings (last updated Oct 6), Outside Eats' Peninsula list. Not readable from the
session: sfchronicle.com — its November round-up included — and the Press Democrat closures tag
(robots). Marked in the `Closed` column, same method as the first run (four `M` cells added in
`sheet1.xml`, one new shared string, nothing else changed; backup
`archive/Food + Drink (pre-closures-2 20261203).xlsx` — the plain name was taken by the first run):

| Row | Location | Closed | Evidence |
|---|---|---|---|
| Jerry's Roast Pork | San Francisco (2 Embarcadero Center) | closed Oct 2026 | its own site reads "WE'RE PERMANENTLY CLOSED" (https://www.jerrysroastpork.com/ ); Eater SF Dec 1 (https://www.yahoo.com/lifestyle/food-drink/articles/jerry-roast-pork-cuts-off-235233854.html ); tablehopper Oct 30 had it as paused through the end of the year, so October is the last month it traded |
| Zhuzh | San Francisco (1548 California St) | closed Jun 2026 | the bar's own closing party, "the final day for ZHUZH", Jun 28 (https://ma.to/event/pride-closing-party-zhuzh-28-jun-2026 ); SFist Oct 16: "is no more", Olde Fashioned is in the space (https://sfist.com/2026/10/16/this-week-in-food-11/ ) |
| Shuggie's Trash Pie | San Francisco (3349 23rd St) | closed Jul 2026 | SF Standard Jul 3: last service Jul 11, fittings auctioned (https://sfstandard.com/2026/07/03/shuggies-closing-online-auction/ ); Infatuation July closings |
| Il Fuoco | Sonoma (18350 Sonoma Hwy, Boyes Hot Springs) | closed 2026 | Sonoma Index-Tribune: closing after 10 years, doors close Jan 1 (https://www.sonomanews.com/2025/12/22/sonoma-valleys-il-fuoco-to-close-after-10-years/ ); Chronicle February round-up lists it closed Jan 1; Sonoma Valley Sun Jun 3 gives May 31 as the last service (https://sonomasun.com/2026/06/03/kathleen-hill-food-and-wine-news-2/ ) — closed either way, month left out because the sources disagree |

Only Jerry's falls inside the five-week window; the other three turned up in the same sources and were
never swept (the September sweep stopped short of "the rest of SF", and the November Google check
had asked about all three without flagging them).

Not marked: Leo's Oyster Bar (closed Jul 2026 at 568 Sacramento St per SFist, Infatuation and
tablehopper, but the row's address is 351 Divisadero St — the address looks wrong rather than a second
branch; left for the user), Mourad (same doubt as the first run: SFist Nov 20 calls 140 New Montgomery
its "former" space, the row says 2031 Lombard), The Emerald Lounge (1000 Van Ness: the Chronicle's
February round-up has it closed with the owner looking for a new space, Yelp and MapQuest titles say
CLOSED, but no page about the place itself could be read), Simmer & Steamer (Infatuation: the 222
Battery St shop closed Sep 2026; the row is a chain), Donaji (tablehopper Oct 30: temporarily closed
since mid-October, details paywalled), Jandii (Sunset café shut by the November flooding), Saigon
Seafood Harbor (Richmond, "temporarily shutters" — the row's note already says so), Nudi Blue
(temporary, August), Puerto Rican Street Cuisine (closed after a fire, September). Branch-only and
so not closures of the row: Popeyes (599 Divisadero), Square Pie Guys (Palo Alto), Hi-Way Burger (North Beach), Montesacro (Marina), B.
Patisserie (Union Square kiosk), Kitchen Story (Castro; the row is College Ave). Moves and
renovations: Sasa (moves within Japantown after Dec 20), Flour & Branch (now 155A South Park),
Trattoria da Vittorio (new owner, reopened), Cotogna (renovation from Jan 15).

## Missing locations — verified 2026-09-06, written in 2026-09-07

All applied directly to the workbook (not through the app), with the matching log rows
relocated so venue identity resolves:

| Row | Location written |
|---|---|
| Hang Ah Dim Sum | **Santa Rosa, CA** |
| Bollywood Kitchen | Healdsburg, CA |
| Arandas | Healdsburg, CA |
| Anna's Seafood | Petaluma, CA |
| El Coyote | Sonoma, CA |
| Tokyo Central | Emeryville, CA |
| Centurión Lounge SEA | Seattle, WA |
| Raimondo Park | Oakland, CA (1800 Wood St) |

**Hang Ah** is two different places and the list holds both: `Hang Ah Tea Room` is the SF
Chinatown one at 1 Pagoda Pl, and `Hang Ah Dim Sum` is **Santa Rosa** — corrected on
2026-09-07 after it was first filed under the Tea Room's SF address. Its 25 logged rows
moved with it. Do not merge the two.

**Raimondo Park** was the other open question: the log's vendors are "Ballers Grill" and
"Cocktail Cart", which identify it as **Raimondi Park**, 1800 Wood St, West Oakland — the
Oakland Ballers' ballpark. The row keeps the workbook's spelling; only the location moved.

**Mezclá** is still blank on purpose — the row's own note says *Food truck*, and its one
logged item (Wisconsin Cheese Curds) turns up again as a **vendor at an SFCFC match**.
A truck has no fixed location, so it stays in the no-location group.

53 log rows carried stale location text for these eight (`North Bay, CA`,
`Prior repository`, `International Chain`) and now carry the venue's real location.

## Location spelling normalised (2026-09-07)

21 rows were filed under `san francisco` / `sf, ca` rather than `San Francisco, CA`,
which splits venue identity because identity is name + location. 20 were rewritten to the
canonical form. The 21st, **Lucania** (`sf, ca`), was the same venue as an existing
`San Francisco, CA` row, so it merged into it under the standard rule (lowest row kept,
first non-empty wins) and the twin was deleted — the table is now 2214 rows.

Worth a guard in the app: the location field should canonicalise on save, or the data check
should list rows whose location differs from a known location only by case or abbreviation.

## Open items (workbook state after the 2026-09-07 pass)

**Every logged row now resolves to a venue.** Unmatched log rows went 208 -> 38 -> **0**, and
`Has Menu Detail` rows with nothing logged went 54 -> 29 -> **0** (the orphan flags were
cleared outright — if a flag cannot be tied to an ordered item it is noise). 2219 venues,
990 logged items, 41 rows with no location.

Two things had been happening in the log: real spelling drift, and names simply shorter than
the venue row ("Laureate" for The Laureate, "Roof 106" for Roof 106 at The Matheson, "Levi's"
for Levi's Stadium). About 190 log rows were repointed at their venue and given its location.

Five venues were **added** for names that had been logged against nothing:

| Added | Location | What it is |
|---|---|---|
| As Quoted | San Francisco, CA (3613 Sacramento St) | restaurant on Sacramento St |
| SFCFC | San Francisco, CA | San Francisco City FC — match catering; the log's vendors (Adelita's Antojitos, Chairman Bao, Chidos Pizza, El Fuego, Mezclá, Saltwater bakeshop, Tacos King Maya) rotate by venue |
| SFO | San Francisco, CA | the airport — many vendors under it, "The Club" so far |
| El Yucatero | San Francisco, CA | |
| Maison | *unconfirmed* | logged under `North Bay, CA`; its items (Burrata, Troubadour Grilled Cheese) point at Healdsburg but nothing confirms it — **ask before filling it in** |

SFCFC and SFO behave like Levi's Stadium and Raimondo Park: one venue row, many vendors
underneath it in the log. The vendor column is what carries the detail.

**Jane** and **Réveille** are separate chains, not duplicates — their several rows are real
branches. The log rows that named only the chain were attached to the chain-level rows
(`Jane the Bakery`, `Réveille Coffee Co.`, both `Local Chain`), which is where they were
already filed.

Remaining:

- **41 rows with no location** — fine by design; single-location places, chains, and the
  one food truck.
- The **Repair menu flags** and **Attach logged items** buttons should now report nothing.
  If either starts finding rows again, something upstream is writing names that do not match.

## Write-through: a read that has not caught up (2026.09.19-1)

Graph serves the **pre-write copy** of a table for a moment after a write. `loadAll()`
straight after a write therefore rebuilt the list from the old table: a deleted place was
still on it, and a place just entered was missing from it — which also meant its category
was missing from the suggestions. The three reported faults were one fault.

The fix is an intent overlay, not a longer wait:

- `pendingAdds` / `pendingDeletes` hold what was just written. `applyPending()` runs inside
  `loadAll()` — after the rows are mapped, before the indexes are built — and re-applies the
  intent to whatever came back. An entry **clears itself** as soon as a read agrees, so a
  stale entry cannot outlive the truth.
- `loadUntil(test, tries)` re-reads (0ms, 300ms, 600ms) until the read reflects the write.
  The overlay is what keeps the screen right if it never does.
- A pending row carries **`index: null` and `pending: true`**. It can be found, listed and
  logged against, but nothing may PATCH or DELETE against it — a guessed index writes to
  whatever row happens to sit there. `resolveVenue()` waits for the real index and throws
  `pendingError` rather than returning a pending row, and every repair/bulk pass selects
  from **`liveVenues()`** (`markChains`, `unmarkedChainRows`, `chainUmbrellaRows`,
  `duplicateGroups`, `strayLogRows`, `findDataIssues`).
- Nothing is invented: an entry only ever hides a row that was deleted or shows a row that
  was written.

`tests/smoke.mjs` models the lag — `app({ stale: n })` serves the pre-write snapshot for the
next `n` venue reads. The new checks run at `stale: 20`, so the read never catches up inside
the retry window and only the overlay can keep the list honest.

## Categories typed for the first time (2026.09.19-1)

Suggestions were derived from the sheet alone, so a brand-new cuisine was not offered until
the read caught up, and was gone for good if its one row was deleted. `rememberCategory()`
now keeps every category typed (`saveForm`, the order path) in `localStorage` under
`eatdrink.categories`, and `categoryOptions()` returns the sheet's own first, most used
first, then anything typed that no row carries.

The sheet stays the record — this is only a list of what has been typed, and it is
**per browser**, so a category typed on the phone is not offered on the laptop until a row
carries it. A workbook-backed list (its own sheet + table, added through Graph, never
openpyxl) is the fix if that starts to bite.

The **filter dropdown is deliberately left out of this**: it filters rows, so an entry no
row carries would only ever return nothing.

## Ordering at a place that is not on the list — already built (2026.09.19-2)

**This path already existed** and needs nothing added. On the ordered sheet, type the place
in *where* and the dish in *what*; the **+** beside the copy line opens location and cuisine,
and confirming writes the venue row and the log row together and marks `Has Menu Detail`
(`addPlaceThenLog`, shipped 2026.09.06-5). Pressing add with a name the list does not have
gets to the same place on its own.

A `log an order` chip was added in `-1` and **taken out again in `-2`**: it was a second door
into a room that already had one. If the path ever feels buried, the fix is the copy on the
existing line, not another entry point.

What does belong to the recent work: `showJustEntered(name)` puts what was just entered in
the search box. The list shows nothing until something is being searched for, so a place
entered — through the form or through the ordered sheet — would otherwise land behind an
empty screen and read as lost.

## Copy (2026.09.19-2)

One voice, and it is lowercase. Sheet headings and buttons read as the app talking, not as a
form: `ordered`, `add a place` / `edit place` (was *Add Spot* / *Edit Spot*), `add several
items` (was *Log eaten*), `data check`, `+ add items`, `+ add category`. Placeholders are
lowercase throughout — `search…` (a real ellipsis), `where`, `what`, `location`,
`cuisine (optional)`, `vendor (optional)`, `category`, `item ordered`. **Field labels keep
their capitals** (Name, Category, Location, Rating, To Order, Notes): they name workbook
columns.

Alerts are one plain sentence and end in a full stop — `Enter a name.`, `Enter an item.`

## Nearest — what was broken and the fix (2026.10.01-1)

Three faults, one symptom ("the location function is not working"):

- **The refine step never ran.** `refineNearby()` called the US Census geocoder, which
  sends no `Access-Control-Allow-Origin` header, so the browser refused every request and
  the loop broke on the first one. In the workbook only 5 rows had ever reached `exact`;
  1702 sat at `zip` and 328 at `city`. It now calls **OpenStreetMap Nominatim**
  (`access-control-allow-origin: *`), one request every 1.1 s per their usage policy,
  at most 12 per tap.
- **Places added through the app never appeared.** `saveForm` / `addPlaceThenLog` write
  no Address, Lat or Lng, and `distOf()` dropped any row without coordinates — 220 rows,
  i.e. everything entered since the import. `coordsOf(v)` now falls back to the centroid
  of the other rows filed under the same Location (`buildLocCentroids()`, rebuilt on every
  `loadAll()`), never written to the workbook. That places 113 of the 220; the other 107
  have no location (chains, by design) or a location no other row shares.
- **A precise fix timed out indoors.** `enableHighAccuracy` with a 10 s timeout failed
  with a bare alert. It now tries precise for 8 s, then a coarse fix (15 s, 5 min cache);
  a permission denial (code 1) is not retried and says where the iPhone setting is.

Refine rules: a row with an Address is looked up by address and stored as `exact` only on
a street-level match (`place_rank >= 26`). A row without one is looked up by
`name, Location` and stored as `name` only when OSM classes it as a business and it lands
within 25 miles of where the row already sits. Chains, pseudo-locations, closed rows and
airports are skipped. `PRECISE_GEO = ['exact','verified']` carry no asterisk; `name`,
`zip`, `city` and borrowed centroids do. `name` rows are not looked up again
(the old code also re-geocoded `verified` rows and would have downgraded them).

### Where "nearest" measures from (2026.10.01-2)

On the Mac the browser kept reporting home (Presidio Heights) when the user was
elsewhere. Nothing in the app carries a location; the position is whatever the browser
hands back. So: both `getCurrentPosition` calls use `maximumAge: 0` (no cached fix);
`#nearWhere` shows *your browser puts you near <neighbourhood, town> (within N ft)*,
named by a Nominatim reverse lookup; and **not here?** opens `#nearInput`, where a typed
street, neighbourhood or town (Nominatim search) replaces the browser's position
(`manual: true`, shown as *from <place>*). A denial or failure opens the box too.

### Bulk geocode (2026-10-01)

The code fix alone did not fix the list: from Presidio Heights the top 40 "nearest" were
all on one point (the 94118 ZIP centroid, 0.66 mi each, alphabetical), and 260 rows shared
a single San Francisco point. 12 lookups per tap would take months. So every address not
already `exact`/`verified` went through the **Census batch geocoder** in one request from
the sandbox (server side, so CORS does not apply): 1707 sent, 1640 matched, 65 no match
(mostly Ferry Building suites and SFO terminals), 2 ties. Written as `exact`.

Written by patching only the Lat/Lng/Geo Precision `<c>` elements in
`xl/worksheets/sheet1.xml` of the original zip, re-zipped in the original part order —
**not** by saving through openpyxl, which rewrote every text cell as `inlineStr` and
dropped `sharedStrings.xml`. Verified: 4920 cells changed, none outside those three
columns, table ref unchanged. Backups: `archive/Food + Drink (pre-geocode 20261001).xlsx` (the workbook as of the morning, before ten To Order/Notes edits made later that day - the geo columns there are the old ZIP/city values, usable to roll back by address) and `archive/Food + Drink (post-geocode 20261001).xlsx` (the state right after the patch).
The workbook changed twice while this was being prepared (the app's refine had already
written 21 rows), so the patch was re-run on the newest copy and written immediately;
re-run against a fresh stage if it ever needs repeating, keyed by address, never by row.

## Working on this across sessions

Chat threads are disposable; this file is not. The routine:

1. **Knowledge lives here, not in the thread.** Anything worth surviving — a data-model
   fact, a convention, a UI decision, an open item — gets written into this file in the
   same commit as the change that prompted it.
2. **The repo moved** (2026-09-19): `Apps/eat + drink` -> **`WIP/eat + drink`**. GitHub
   Desktop was still pointed at the old path and opened on *Can't find "food-drink-app"*;
   it was relocated to the new one, so it is correct again. Nothing else referenced the old
   path.
3. **Start each work block in a fresh Cowork session**, linked to the Mac, with exactly
   two folders connected — no more:
   - `~/Desktop/Invisible Hand/WIP/eat + drink/food-drink-app`
   - `~/Library/CloudStorage/OneDrive-Personal/the list/Food + Drink/Claude`

   Connecting the parent `WIP/eat + drink` (as this session did) works — the repo is the
   only thing in it — but the repo folder itself is the tighter grant, and connecting both
   would deliver the same files under two mount paths.
   Opening line: *"read CLAUDE.md in food-drink-app, then …"*. That is the whole handoff.
4. **Run the tests before and after any change**: `node tests/smoke.mjs` (`npm i jsdom`
   once). They stub MSAL and Graph, so the live workbook is never touched.
5. **Verify every write, and give each write a fresh staged filename.** The bridge
   appears to cache by staged path: committing a second, different file from the *same*
   staged path silently delivered the OLD bytes (seen twice on 2026-09-06 — index.html and
   CLAUDE.md). Write to a new name (`index-v22.html`) each time, then stage the file back
   from the Mac and compare `md5sum` before committing in git.
6. **Verify every write.** A `device_commit_files` call has reported success while the
   Mac still held the old bytes. After writing a file to the Mac, stage it back and compare
   (`md5sum`) before committing it in git; only then push.
7. **Push**: GitHub Desktop, per the convention above. If its change list shows 0 files
   while the tree really has changes, or its menus come back disabled, it has lost track —
   click it to the front once and it re-syncs. The cloud sandbox's git proxy
   refuses credentials for this repo unless `nameisredacted/food-drink-app` is added to
   the session's authorized sources — do that and pushes can happen straight from the
   session instead. **Done on 2026-10-01**: adding the repo with push access, cloning it
   into the sandbox, and pushing from there works, no GitHub Desktop needed.
8. **An empty folder by the same name (2026-09-30).** A session connected
   `WIP/eat + drink` and found it empty. It was not a permission problem: a new, empty
   `eat + drink` had been created that afternoon, and the repo was sitting in
   `WIP/eat + drink 2/food-drink-app`. An empty folder lists the same as a folder the
   app cannot read, so check the parent's names (a names-only listing of `WIP` works
   without a grant) before blaming permissions. Fixed by deleting the empty one and
   renaming `eat + drink 2` back. `Apps/` now lives inside `WIP/` and holds only
   Random Number Generator. The OneDrive workbook must be staged (`device_stage_files`)
   before openpyxl can open it - reading it in place fails with *Resource deadlock
   avoided*. And per item 5: a second commit to the same staged path delivered the first
   file's bytes again on this date too (the archive backup), so give every write a new
   filename.

## Testing

`node tests/smoke.mjs` (needs `npm i jsdom`). It loads `index.html` in jsdom with MSAL and
Graph stubbed, drives the real handlers, and asserts on the rows the app would have written.
No network, no OneDrive, nothing touches the live workbook.

## Out-of-town places live elsewhere (2026-10-20)

Hometown is the nine Bay Area counties (Alameda, Contra Costa, Marin, Napa, San Francisco,
San Mateo, Santa Clara, Solano, Sonoma). Places outside that line belong to the separate
**out of town** app (`../out-of-town`, workbook `Out of Town.xlsx` beside this one), not here.
On 2026-10-20 the 28 rows outside that line (24 with an out-of-town Location, plus All'antico
Vinaio, Broken Shaker, Croft Alley and Erewhon, whose notes named only non-Bay-Area cities)
and their 5 Menu Details rows were removed from `Food + Drink.xlsx` — table now 2259 venues,
1086 logged items. Backup: `archive/Food + Drink (pre-move-out 20261020).xlsx`. Removed by
deleting `<row>` elements in the zip and renumbering, with table refs, `dimension` and the
shared-string count updated; every other row verified identical to the original.

2026-10-19: a second pass moved the 6 **San Luis Obispo, CA** rows (Ox & Anchor, Feral Kitchen +
Lounge, The Palm Theater, Silver Bar & Cocktail Lounge, Black Sheep Bar & Grill, Sidecar) and their
10 Menu Details rows out — table now 2253 venues, 1077 logged items. The first pass had matched a
city list frozen at the 10-13 check, so cities added after it slipped through; classify every
Location against the nine-county line on any future sweep. Backup:
`archive/Food + Drink (pre-move-out SLO 20261019).xlsx`.

## Already ordered, addresses, categories (2026.10.28-1, -3)

**Already ordered — withdrawn 2026.10.29-1.** The strike described below is gone: no To Order
item is struck anywhere in eat + drink (user, 2026-10-29: "strikethroughs shouldn't be in the local
food and drink app"; "if it's eaten it should be in ordered"). What set it off: **Almond Croissant**
on both `Arsicault Bakery` and `Ariscault Bakery` (SF) was struck because the log has almond
croissants at Abanico Coffee Roasters and Q Specialty Coffee — never at Arsicault. An item eaten at
a place leaves its To Order through **ate it** and lands in the log; an item had elsewhere stays
plain. `.hadx`, `orderedAt`, `buildOrderedIndex()` and `alreadyOrdered()` were removed;
`wantCell` / `wantHtmlFor` render plain text; `itemKey()` stays for `nameWords()`. 40 items had been
struck on the live list. Search still finds a place by any To Order item or anything logged at it.
**Arsicault merged (2026-10-29, through the live app's Graph calls; user: "ariscault is a chain").**
Two rows, identity name + location both SF: row 600 `Ariscault Bakery` | `Chain` | SF | `Almond
Croissant; almond chocolate croissant; ham and cheese croissant` | 397 Arguello Blvd, exact point; row
604 `Arsicault Bakery` | `Bakery` | SF | `Almond Croissant, Chocolate chip Cookie` | no address, OSM
`name` point near Mission Bay. Row 604 was deleted and row 600 became `Arsicault Bakery` | `Bakery` |
SF | `Almond Croissant; almond chocolate croissant; ham and cheese croissant; Chocolate chip Cookie` |
Arguello address and point kept | **Chain `x`**. Category is `Bakery`, not the old `Chain` label — the
Chain column carries that now. Neither row had logged items. 2279 venues.

History, kept for reference: the user's rule had been: To Order is for unique dishes, not the same item in a
second place. An item on any To Order that the Menu Details log shows was already ordered — at
this place or any other — is **struck through** (list line and detail sheet), a 1px line and
nothing else, as in Notes and the travel app (2026.10.28-2 dropped -1's grey and caption line);
*already ordered at X* / *here* is the hover title. Nothing is removed or written. Identity is the item text through
`itemKey()`: case, accents, punctuation, a plural `s` and a count (`6 kumamotos` = `kumamoto x6`)
are ignored, nothing else — so **a regional or otherwise labelled item is its own thing** (user,
2026-10-28: `Kumamoto, Humboldt Bay` never matches a plain `kumamoto`). No product table, no
aliases: that was proposed and rejected as too much.

To Order splitting (`splitItems`): `; ` separates items; a value with no semicolon at all still
splits on commas (older rows), but once a `;` is present a comma belongs to the item.

**No address.** The data check's old *Missing coordinates — excluded from nearest* line (200+) was
wrong on both counts — those rows borrow their town's centre — and what was really missing was the
address: every place entered through the app has none. The data check now lists **No address**
(not chains, not closed) and **Look up N places** runs one Nominatim lookup per place (1.1 s apart,
the button turns into *stop*): `name, Location`, `addressdetails` + `extratags`, accepted only for a
business class with a house number, a distinctive name word in common (`nameWords`, filler like
*the / cafe / bar* ignored — so *Rose Street* does not answer for *Rose Street Diner*) and within
25 mi of where the row sits (same town when there is no point). Writes the street address and OSM's
point, Geo Precision `name`. Every write reads the row back by index first (`liveRow`) and re-finds
it if rows moved — the run takes minutes and the phone may edit meanwhile. Places OSM cannot find
are remembered per browser (`eatdrink.lookupMisses`), not asked again, and listed by name so the
address can be typed: the form now has an **Address** field; a new or changed address clears
Lat/Lng/Geo so nearest geocodes it by address (street-level = `exact`).

**Categories are only what the user typed (2026.10.28-3).** `Restaurant` was a fossil of an early
build that filled blank categories with it (the user, 2026-10-28) — not a type. The 230
`Restaurant` cells were set blank in the workbook (backup
`archive/Food + Drink (pre-restaurant-clear 20261028).xlsx`, only those cells changed). The -1 build's
generic-category handling is gone: nothing is hidden or filtered from suggestions, and the
data-check lookup writes the address and point only, never a category (no OSM cuisine). The
other ~1,150 categories predate the Sep 7 workbook (`archive/Food Repository.xlsx`); about 655
match the user's own `to eat` / RBC / bars sheet names, the rest could not be traced either way
and were left for the user to decide.

**Chains in nearest — open, options given to the user (2026-10-28), nothing built.** Recommended:
a Branches table (Chain | Address | Lat | Lng) filled once for the nine counties by a data-check
lookup per chain (Nominatim, bounded to the Bay Area box), nearest showing each chain once at its
closest branch. Alternatives: live lookup per nearest tap (slow: one request per chain per second),
Overpass `brand:wikidata` in one query (fast, but overpass-api.de has been answering some browser
requests with 406 and no CORS header — could not be tested from the session).

## Excel asleep, nearest, hours (2026.11.12-1)

### "Could not load your file … 401 FileOpenUserUnauthorized" — Microsoft, not the app

On 2026-11-12 every `/workbook` call returned
`401 FileOpenUserUnauthorized — You do not have permissions to open this file in the browser`.
What was checked, in the live page: the token was good; `GET /me/drive/root:/…/Food + Drink.xlsx`
returned 200 (195 KB, modified two days earlier); quota normal; `v1.0` and `beta` both 401; and
**`Out of Town.xlsx` got the same 401** — so it is the account's Excel service, not this
workbook or this app. Microsoft's Excel (WAC) back end stops answering for some personal
accounts; it is a long-standing, unresolved fault on their side (OfficeDev/office-js#4506,
microsoftgraph/microsoft-graph-explorer-v4#3014), and Microsoft's position there is that Excel
on consumer OneDrive is not properly supported.

**What clears it: open any workbook once in Excel for the web.** The drive item's `webUrl`
(`onedrive.live.com/…/doc.aspx?resid=…`) was opened in a browser tab, and within seconds
both workbooks answered 200 again and kept answering after the tab was closed. Expect it to
come back; forum reports have it recurring daily for some accounts.

Do **not** look for the cause in the workbook (a broken table gives `501 FileCorruptTryRepair`,
not 401), in the sign-in, or in permissions/consent. And the file cannot be read around Excel
from the browser: `/content` and `@microsoft.graph.downloadUrl` both land on
`my.microsoftpersonalcontent.com`, which sends no CORS header.

What the app does about it now:

- `graph()` marks that response `excelAsleep`.
- **Every read that works is saved on the device** (`eatdrink.snapshot` in `localStorage`:
  the raw rows of both tables, written 300 ms after `loadAll()`). When a start-up read fails
  for any reason and a copy exists, `useSnapshot()` shows it **read-only**: `readOnly` is set,
  the `+` is hidden, `graph()` refuses every non-GET before it reaches Microsoft, and
  `#staleBanner` says when the copy was saved and — for the asleep case — carries
  *open the workbook in Excel* (`setWakeLink()` points it at the workbook's own `webUrl`).
  Coming back to the page re-reads (`refreshIfStale`), and the first read that works calls
  `clearStale()`: banner gone, `+` back.
- No saved copy yet (a new device): `showAsleepGate()` says what is wrong in one sentence with
  the same link, and `retryIfAsleep()` tries again when the page regains focus.
- A write that hits a sleeping Excel while the list is live gets a plain alert and the same
  banner; the list stays as it is.

The out-of-town app has the same exposure and none of this yet.

### Nearest ranks only places that have a point of their own

The complaint was "still just zip code level in alphabetical order". The top of the list
from Presidio Heights was in fact street-level (1651 rows are `exact`), but **226 rows sat on
one point in the middle of San Francisco** (`city`), 32 on ZIP centroids, and every row with no
coordinates borrowed its town's centre — another ~100 on one point for SF. `Array.sort` is
stable, so each clump came out in sheet order, i.e. alphabetical, and anyone standing near the
Mission saw a couple of hundred alphabetical rows *first*.

- `isPlaced(v)`: own coordinates **and** Geo Precision `exact`, `verified` or `name`.
- `render()` with `state.near`: placed rows only, by distance. The rest are counted in
  `#geoNote` — *N more with no street address, not ranked · list them* — and `state.nearRest`
  shows them instead, by town (distance labelled *town centre*), then by name. If a search
  matches only unplaced rows they are shown straight away.
- The asterisk and *approximate — refines as you use it* are gone. `refineNearby()` is unchanged
  and still upgrades the closest unplaced rows a dozen at a time.
- **Closed places are left out of nearest altogether** (they were listed, in red). Nothing else
  about closed rows changed: still never deleted, still shown in search as records.

Not placed as of 2026-11-12: 281 `city`, 32 `zip`, 253 with no coordinates (133 of those have
no Location — chains, by design). The fix for a row is an address: the data check's
*Look up addresses* (Nominatim, per row) or *Look up hours* below (places unique names).

### Hours

`Hours` holds OSM `opening_hours` text. `parseHours()` handles day lists and ranges, several
spans a day, spans past midnight, `off`/`closed`, `24/7`; anything else (months, weeks,
sunrise, `17:00+`) returns null, the detail sheet shows the text as written and no open/shut
claim is made. The clock is always `America/Los_Angeles` (`pacificNow()`), not the device's.

- List rows (search and nearest): `open until 10 pm` (green) / `opens 5 pm` /
  `opens tomorrow 11 am` / `opens Tue 5:30 pm`. **Never the word "closed"** — in this app that
  means gone for good. Detail sheet: the week, Mon–Sun, *shut* for a day off.
- The edit form's literal record now carries `closed` and `hours` (it would have blanked them).
- Data check ▸ **Look up hours**: one Overpass request for every named food/drink place in the
  nine-county box (`HOME_BOX`), matched locally (`matchOsm`): same name (`placeKey`, which
  unlike `itemKey` does not drop a leading number — "20 Spot" is not "Spot") within ~600 ft of
  a placed row; or the only place within ~250 ft whose name starts with the row's or vice
  versa. Sharing a word is not a match (the test case is *Thai House* / *Lers Ros Thai*).
  A row with no point is matched only to a name that exists once on the whole map, within 6 mi
  of its town: it gets the point (`name`), the address if OSM has one (with OSM's town when
  it gives one — 2026.11.12-2: *Fava* is filed under Oakland and stands on Vine St, Berkeley),
  and the hours.
  Each write reads the row back first (`liveRow`), as the address lookup does.

**OSM is a partial source.** Measured on the San Francisco rows on 2026-11-12: OSM had 4,706
named food/drink places, 2,195 of them with hours; of 1,134 placed open non-chain SF rows,
556 matched by exact name and 321 of those had hours. Roughly a third of the list gets hours
this way, and OSM hours can be stale. **It cannot say a place has shut for good** — OSM
simply drops or retags those. Google's Places API (New) has both (`regularOpeningHours`,
`businessStatus: CLOSED_PERMANENTLY`) and would cover nearly everything, but it needs the
user's own API key and billing account; put to the user on 2026-11-12, who answered
"keep it free" — built in 2026.11.12-5, below.

Tests: `app({ asleep, snapshot, osm })` in `tests/smoke.mjs` model the 401, the saved copy and
Overpass. 123 checks.

**A column added through Graph, then a stale read (2026.11.12-3).** The first live run of
*Look up hours* added the `Hours` column and failed on its first row:
`400 InvalidArgument — The number of rows or columns in the input array doesn't match the size
or dimensions of the range`. The `loadAll()` straight after `ensureColumn()` was served the
pre-write, 13-column copy (the same lag as *Write-through* above), which set `mainWidth` back
to 13, and `objToRow()` then wrote 13 cells into a 14-column table. Nothing was written; the
column stayed. `minWidth` now records the width after any column this session adds and
`ingestVenues()` never goes below it. The same hole was there for `Chain` and `Closed`.

**Long runs hold a workbook session (2026.11.12-3).** Without one, every Graph call makes Excel
open the file again: the first live run wrote a row every 2.5 s (read-back + PATCH), 27 minutes
for 671 rows. `openSession()` / `closeSession()` wrap the hours run; `graph()` sends
`workbook-session-id` while one is open and drops it and retries once if Excel says the session
is gone. Everyday edits do not open one.

**Overpass can simply stop answering (2026.11.12-4).** After three large queries in an hour
`overpass-api.de` held the fourth open for over four minutes (its `/api/status` did not answer
either), and with no timeout the button sat on *asking OpenStreetMap…*. Each host now gets
100 s (`OVERPASS_WAIT_MS`) before the next one in `OVERPASS_HOSTS` is tried.

**The live run, 2026-11-12** (through the app's own button, in the desktop app's browser pane;
backup first: `archive/Food + Drink (pre-hours 20261112).xlsx`, a OneDrive copy of the workbook
as it stood). Overpass answered in 55 s with 26,254 places for the nine counties, 9,754 with
hours. 1,131 rows matched; **626 rows got hours** (595 in syntax the app understands, 31 shown as
written) and **97 rows with no point were placed** (78 with a street address). Open rows with a
point of their own went 1,709 -> 1,806; left out of the nearest ranking 445 -> 348. Geo Precision
after the run: 1651 `exact`, 170 `name`, 220 `city`, 27 `zip`, 223 none. Venues (2291) and logged
items (1146) unchanged. It took three goes: 88 rows at 2.5 s each before the session fix, a
hang on Overpass, then 580 rows in about two minutes. The 97 placements were read through
before the run; *Le Marais Bakery* and *Papalote* have more than one branch and OSM lists one,
so their point is that branch.

## Google Maps (2026.11.12-5)

The user's two answers on 2026-11-12: **"keep it free"** (Google, but never past its free
monthly allowance) and **"hide"** (closed places are hidden from nearest, not deleted — the
standing rule holds).

**What Google allows to be kept decides the design.** Its Places policies: *"You must not
pre-fetch, cache, or store Places API content beyond the allowed exceptions"*; the place ID may
be stored indefinitely, a latitude/longitude for 30 days, nothing else. So Google's hours,
addresses, points and business status are **never written to the workbook or the device**, and
hours are not fetched ahead for the list. Do not "improve" this by filling the `Hours` column
from Google or by writing its point onto an unplaced row.

- **Workbook**: `Place ID` and `Checked` only.
- **Live hours**: opening a place's sheet calls Place Details for
  `regularOpeningHours,businessStatus` (`showLiveHours`) and shows Google's week in place of the
  stored OpenStreetMap one, with *Google Maps — read just now*. Held in `liveCache` for the visit
  only. If Google lists the place as permanently or temporarily closed the sheet says so; it is
  not marked. No key, no Place ID, a 429 or any failure: the stored hours stay, silently.
  List rows (search, nearest) show the stored OSM hours only.
- **Data check ▸ Check with Google** (`findOnGoogle`): Text Search for
  `places.id,places.displayName,places.location,places.businessStatus`, query
  `name, address-or-location`, biased to the row's point (1.5 km) or its town's centre (15 km).
  A match needs the name rule from the OSM lookup (one name is the other, or its start) **and**
  the place: within 0.25 mi of a placed row, 6 mi of the town centre of an unplaced one. An
  `OPERATIONAL` listing wins over a closed one of the same name (a place that moved leaves its old
  listing behind). 150 rows a tap (`GOOGLE_RUN`), never-checked rows first, then the longest ago
  (`googleRows`), so repeated taps sweep the whole list and then start over (**changed
  2026.12.03-1**: a checked row is not due again for 30 days — see the last section). Every row asked about
  gets `Checked`, found or not. Places Google lists as `CLOSED_PERMANENTLY` are **named in one
  confirm** and only then marked `closed (Google Maps, Mon YYYY)` — a wrong match would turn a
  live place into a read-only record. Closed rows and unplaced chains are not asked about.
- **The key** is typed into data check ▸ *Set Google key* and kept in `localStorage`
  (`eatdrink.googleKey`) per device. Never commit it: the repo and the page are public.
- Renaming a place or changing its Location clears `Place ID` and `Checked`.

**Free is enforced on the key, not in the app.** Google's own pages (checked 2026-11-12):
each Pro SKU has 5,000 free requests a month and each Enterprise SKU 1,000; `businessStatus`,
`displayName`, `location` are Text Search Pro; `regularOpeningHours` is Place Details
Enterprise; quotas are per API method and can be capped per day in the Cloud console (with a
warning that enforcement lags, so leave a margin). The caps to set: **Text Search 150 a day**
(4,650 a month) and **Place Details 30 a day** (930 a month). With those the bill cannot leave
zero whatever the app or a second device does; the app only reacts to the 429 (the run stops
and says the rest can go tomorrow; a sheet shows the stored hours). A billing account with a
card is still required by Google to issue the key.

`places.googleapis.com` answers the browser from the Pages origin (CORS checked from the live
page with a dummy key: a readable 400 `API_KEY_INVALID`, not a blocked request). The legacy
`maps.googleapis.com/maps/api/place/…` endpoints do not; do not use them.

**Not yet run against a real key** (it since has been — 2026-11-13/14, see the last section) — none existed when this was built. The request and response
shapes are from Google's reference (periods `{open:{day,hour,minute},close:{…}}`, day 0 =
Sunday; always-open is one period opening Sunday 0:00 with no close; `BusinessStatus` enum),
and the tests stub them (`app({ google, googleKey })`). The first real run is the test.

Tests: 151 checks.

## Excel asleep — second time, same day (2026-11-12, evening)

It came back within three hours: the last good read was 3:57 pm, and by 6:48 pm every
`/workbook` call was 401 again. The fallback did what it was built for on the real thing —
the page opened on the 3:57 pm copy, read-only, with the banner and the link to the workbook's
own `webUrl` — and the first read that worked cleared it (`readOnly` off, banner gone, `+` back).

Two things learned:

- **The app cannot wake Excel by itself.** `POST …/preview` returns an embeddable URL
  (200, on `my.microsoftpersonalcontent.com`); loading it in a hidden iframe and waiting a
  minute left the API at 401. Do not spend time on that route again. Waking takes a real
  page load of the workbook in Excel for the web, which only a tap can start.
- **Sometimes Excel for the web is down too.** The first attempt to open the workbook got
  Microsoft's own `503 — Something went wrong. This is a temporary issue`; the second, a minute
  later, loaded, and the API answered 200 as it did. When the link leads to that page there is
  nothing to do but try again shortly; the saved copy is what keeps the list usable meanwhile.

At this rate the list will often open read-only. Reading is covered; adding or changing needs the
tap. A store that is not Excel on a personal OneDrive is the only thing that removes the problem,
and that is a decision for the user — not started.

## Excel timing out, and the saved copy first (2026.11.12-6)

Late on 2026-11-12 the failure changed shape: `504 {"error":{"code":"UnknownError","message":""}}`
from `/workbook` after about 45 seconds, on the user's Safari and in the desktop app's browser
pane alike. Opening the workbook in Excel for the web cured it exactly as it cures the 401 — the
next read took 2.7 s. So `isExcelAsleep()` now also covers 502/503/504, and those get the plain
sentence and the *open the workbook in Excel* link instead of the raw Graph text.

**Start-up no longer waits on Excel.** If the device holds a saved copy, `startApp()` shows it at
once (`showLoadingNote()`: a quiet grey line, *showing the list as saved … while the live one
loads…*, read-only) and the live read replaces it when it lands; `clearStale()` inside `loadAll()`
takes the note down and brings the `+` back. If the read fails the copy stays and the banner turns
into the error. A device with no copy still gets the spinner. `refreshIfStale()` stands down while
`starting` is set so a focus event cannot start a second read on top of the first.

Tests: `state.slow` (ms added to every workbook call) and `asleep: 504`. 155 checks.

Google set-up, same night: the Cloud quota page for Places API (New) does list
**SearchTextRequest per day** and **GetPlaceRequest per day** (user's screenshot), but a Free Trial
billing account cannot change a quota. No caps during the trial — it cannot be billed — and they
are to be set (150 and 30) on the day the account is upgraded to paid, about mid-February 2027.
Google asked for a one-time $30 prepayment before the billing account would go active (its
docs: refunded if unused when the account is closed); whether it was paid is not recorded here.

## Google: the loop stopped, the misses listed (2026.12.03-1)

**What happened on 2026-11-13/14.** The first runs with the user's key worked, so the request
and response shapes above are confirmed against the real API. The sweep was finished inside two
days: on 2026-11-14 every one of the 2,062 eligible open rows carried a `Checked` stamp —
1,731 with a `Place ID`, 331 without — and 76 rows had been marked `closed (Google Maps, Nov 2026)`.
The user kept tapping *Check 150 with Google* and reported "the same response 127/23 and no
updates". Nothing was failing. `googleRows()` treated every open row as due, so the button never
read *Nothing to check*; each tap asked again about the 150 rows checked longest ago, and since
about 16% of the list does not match, every batch came out near the same split. A re-check
rewrites only the stamp, so nothing visible changed, and each tap spent 150 Text Search Pro
requests. Put to the user on 2026-11-14 as two fixes; answered "go" on 2026-12-03.

**Due means new or stale.** `googleDue(v)`: no day in `Checked`, or one more than
`GOOGLE_AGAIN_DAYS` (30) days before today, Pacific. `googleRows()` keeps its order (never asked
first, then longest ago) but only holds due rows, so the button reads *Nothing to check* and is
disabled until a place is added, renamed (that clears `Checked`) or its check goes stale. The
rows stamped 2026-11-13 come due on 2026-12-14; a full re-sweep is about 2,070 requests, a month
apart, inside the 5,000. Do not make every row due again.

**Not matched on Google Maps.** The data check has a line for rows that were asked about and
have no `Place ID` (`offGoogle`), and under the buttons `#diagMisses`: *show the N not matched on
Google Maps*, closed until tapped (`showMisses`). Each row has two actions:

- **open** — the place's own sheet, which already has Edit and *mark as closed*. A rename or a new
  Location clears `Place ID` and `Checked`, so the next *Check with Google* asks about it by itself.
- **ask again** — one Text Search (`askGoogle`, the request half of what `findOnGoogle` was;
  `googleMatch` is the rule). A listing that now passes the rule is kept straight away. If none
  does, the row gets today's stamp and shows what Google returned — name, distance from where
  the row sits, status — each with **this is it**, which keeps that listing's ID (`keepGoogle`);
  if Google has it as permanently closed a confirm offers to mark the row
  `closed (Google Maps, Mon YYYY)`, as the sweep does. Those listings are Google's content: they
  sit in `missSaid` for the visit and are never written to the workbook or the device.

State of the live workbook on 2026-12-03, before any new run: 2,311 venues; 2,069 eligible —
1,717 with a `Place ID`, 328 asked and not matched, 24 never asked (added since the sweep).
**Why the 328 miss has not been examined**: the key is only on the user's device, so no request
could be made from a session. From the names, some are spelling ("Cheezy's Artisn Pizza"), some
are likely listed under another name or more than a quarter mile from the row's point, and some
are probably closed places whose listing is gone. The list is how the user finds out.

Tests: 170 checks.

## Where: search by municipality (2026.12.12-1)

Asked as "there must be a way to search by location". The user's rulings, in order: a typed box
that is always visible; **not "near"** — it is not a distance search; **a whole municipality
only**; the box is labelled **where**. (A first build that ranked by distance from a typed
street or neighbourhood was rejected before it shipped. Do not rebuild it.)

- `#whereBox`, a second line under the search box, placeholder `where`, same `.search` styling.
  It filters to the rows whose **Location column** is that municipality — it is not a text
  search (a place in San Francisco with "Oakland" in its name stays out of `oakland`) and it
  looks nothing up: no geolocation, no Nominatim.
- `townKey(loc)`: `normTxt`, minus a trailing `, ST`. So `oakland` and `Oakland, CA` are one
  town, and the rows filed as `Milpitas` and `Milpitas, CA` come up together. **Part of a name is
  not a town**: `oakl` matches nothing (0 results). Rows with no Location never match.
- Completion is the existing `attachAutocomplete` (`typedOnly`), fed by `whereOptions()`: each
  town once, most used first, the spelling with the state on a tie, `PSEUDO_LOCATIONS` (chain
  and the like) left out. Typing `oak` completes to `Oakland, CA` inline and the list follows.
  The box's own `input` listener is registered after the autocomplete's so it reads the
  completed value.
- `state.where` sits beside `state.query` in `matches()`, so it narrows search, category, the
  rating chips, **pick one** and **nearest** (nearest inside a town). Escape and the clear-all
  `×` empty it. The **nearest** chip, *not here?* and `#nearInput` are untouched.

Location values on 2026-12-12 (2,354 rows, 81 distinct, 158 blank): all `Town, CA` except
`Crockett`, `Vallejo`, `Foster City`, `Milpitas` (no state — these still match their town),
one row filed as `san franci`, and five that are not municipalities: `Chain` (8), `Pop-up` (2),
`Airline`, `Food Truck`, `Clement Street Farmers Market`. Nothing in the workbook was changed.
`Chain` is left out of the suggestions (`PSEUDO_LOCATIONS`); the other four are still offered.

Tests: 182 checks.

## Locations carry no ", CA"; the where dropdown; data check and review (2026.12.12-2)

The user, 2026-12-12: "any partial match should still be included in drop down options; remove
',ca' from every locations; fix san franci to san francisco; do a full data check and review of
the app".

**Dropdown.** `acRank(options, val, max)`; `attachAutocomplete(…, { all: true })` lifts the cap
of 12 for the where box only, so every town the typed text is part of is offered (`san` has 14;
the box scrolls). The list under it is unchanged: a whole municipality or nothing.

**Location is the town alone.** Written 2026-12-12 through the live app's Graph session, one
`PATCH …/columns('Location')/dataBodyRange` per table with `null` for every cell that was not to
change: 2,177 cells in `FoodDrinkTable` (2,176 lost `, CA`; **Le Mil's** went from `san franci` to
`San Francisco`) and 1,062 in `MenuDetailsTable` — both tables, because a logged item finds its
place by name + location. Read back: no other cell differs, 2,354 venues and 1,186 logged items
before and after, no new duplicate, the same 25 orphans and 29 strays as before. Backup:
`archive/Food + Drink (pre-location-strip 20261212).xlsx` (a OneDrive copy taken first).
79 distinct locations now.

What the code does about it:

- `cleanLocation()` drops a trailing `, CA` from a location typed in the form or on the ordered
  sheet, so the state cannot come back and split a town in two. An edit that only drops it is
  not a move (the Google ID stays). **Do not write `Town, CA` into the Location column again.**
- `withState()` puts `, CA` back wherever the town is sent to a map: Nominatim (`refineNearby`,
  `findPlace`) and Google's Text Search. "Albany" alone is Albany, New York. An address written
  by the hours lookup still ends `, CA 94117`.
- `townKey()` still ignores a trailing state, so nothing depends on every row being clean.
- The travel app keeps `City, ST`; this is eat + drink only.

**Data check, 2026-12-12** (the app's own check plus a pass over both tables; nothing below was
changed — the full lists are in `../Claude outputs/eat-drink data check 2026-12-12.md` on the Mac):

- Probably one place entered twice — two rows carrying the same Google place ID: Koi Palace /
  Koi Palace (original location); Troubadour / Troubadour Bread & Bistro; Golden Star Vietnamese /
  … Restaurant; Hong Kong Clay Pot / … Restaurant; Make-Out Room / The Make-Out Room; R & G Lounge /
  R&G Lounge; Sabor Gaucho / Sabor Gaúcho Prime; Saison / Saison Cellar & Wine Bar. Also Galpao
  Gaucho / Galpão Gaucho (two chain rows, no location). The app's duplicate check sees none of
  these: identity is the exact name.
- 25 logged items point at no place (quail + condor 8, Day Moon Bakery 4, Gallina d oro 3,
  Daeho Kalbijjim 2, El Yucatero 2, R+G Lounge 2, Sake'O 2, Angela's Ice Cream + Iggy's 1,
  Dumpling Baby 1); 29 more attach by name with a stale location (boichik bagels 28, El Buen
  Comer 1 — the row is filed under `Chain`). *Attach logged items* fixes the 29.
- 8 rows are filed under the made-up location `Chain`, 7 of them not flagged as a chain
  (*Fix chain rows*). Other non-towns: `Pop-up` 2, `Airline`, `Food Truck`,
  `Clement Street Farmers Market`. 158 rows have no location: 113 chains, 45 not.
- Outside the nine counties and so the travel app's by the 2026-10-20 rule: Santa Cruz (12),
  Folsom (1, Empire Ranch Golf Club).
- Location and address disagree: Fava (Oakland / Berkeley), Saigon Seafood Harbor (Oakland /
  Richmond), Shmash'd Burgers (San Francisco / Belmont), Pizza Hut (San Francisco / South San
  Francisco), and the ten SFO rows filed under Millbrae with San Francisco addresses.
- 64 street addresses are shared by two or more open rows — mostly food halls and a new tenant
  in an old room, but some read as the same place twice (Daytrip / Daytrip Counter, Shoji / Bar
  Shoji, Komaaj / Komooi Mozze Wine Bar, O'Keefes / O'Keeffe's Bar, Unexpected Era / Unexpectedera
  Café, Wilkommen / Willkommen by Black Hammer, Panchita's / Panchito's #2, The Laundromat ×2,
  Thriller Country / Social Club, Standard Deviant ×2).
- Clean: no identical duplicates, menu flags all agree with the log, ratings are only y / - / n /
  blank, no stray spaces, no point outside the nine-county box, every `Checked` stamp parses.
- Counts: 2,253 open, 101 closed (4 still say only `x`); points 1,638 exact / 261 name / 157 city /
  27 zip / 271 none; 335 with no address (284 can be looked up); 659 with hours (33 in syntax the
  app shows as written); 1,718 on Google, 326 not matched, 44 due; 99 categories, 301 rows with
  none (`Bar` / `bar` and `Food Truck` / `Food Trucks` are split); 4 logged items entered twice.

**Review of the code, 2026-12-12** (read end to end; found, not fixed — put to the user):

1. **Search does not fold accents or apostrophes.** `matches()` lower-cases and nothing else:
   `cafe` finds 96 rows and `café` 42, `taquería` finds none, and a curly apostrophe (what an
   iPhone types) finds 34 rows where a straight one finds 263. `placeKey()` already folds both.
2. **"not here?" has no Bay Area lean.** `mission` goes to Mission, Texas (checked against
   Nominatim 2026-12-12); with `viewbox=-123.65,38.95,-121.2,36.85` it is the Mission.
3. **Renaming or deleting a place leaves its logged items behind** — the Menu Details rows keep
   the old name, which is where orphans come from.
4. **An edit writes back the copy the form was opened with** for the columns the form does not
   show (hours, Google ID, chain, closed, point), so a change made on the other device in between
   is undone.
5. `getToken()` sends the page to Microsoft's sign-in on any silent failure, offline included.
6. `readRows()` strips the base from `@odata.nextLink` by string match; if Graph ever pages the
   table and encodes the path differently the second page fails. It has never paged (2,354 rows).
7. `parseHours()` gives up on a comma with no space between day groups
   (`Su-Th 11:00-21:00,Fr-Sa 11:00-22:00`) — most of the 33 hours shown as written.
8. The Google key and the Microsoft tokens sit in `localStorage` for `nameisredacted.github.io`,
   which every Pages site under that account shares (the travel app is one).
9. The empty-list line still reads *type to search, or pick a category*; it does not mention where.

Tests: 191 checks.

## Closed places off every list; hours with a bare comma (2026.12.17-1)

The user, 2026-12-17, re-sent the November ask word for word: "update location based searching.
Still just zip code level in alphabetical order — must add operating hrs and removals of
permanently closed locations", with "all requests approved". Nearest by real distance, hours and
the Google closure check were already built (2026.11.12-1 to -5); what was still short of the ask:

- **Closed places are hidden from every list**, not only nearest: search, where, category, the
  rating chips. `render()` drops them unless `state.showClosed`; `#closedNote` under the count
  says *N permanently closed not shown · show them* and one tap lists them again in red
  (*hide them* puts them away; the clear-all `×` resets it). Still **never deleted**: the row
  stays in the workbook, the detail sheet, ordered page, global log and `reopen this place`
  are unchanged, and nearest never shows them at all. This replaces the 2026.11.12-1 line
  "still shown in search as records".
- **`parseHours()` reads `Su-Th 11:00-21:00,Fr-Sa 11:00-22:00`** (review item 7 of 2026.12.12-2):
  a comma straight after a time or `off` and followed by a day starts a new rule. Most of the
  33 rows shown as written now get an open/opens label.
- The empty-list line mentions where (review item 9).

Tests: 197 checks.

