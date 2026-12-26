# Excel Add-In Recommendations (Hosted Files Only)

This document outlines a hosted-files-only approach for an Excel Add-In that lets users:

1. Multi-select **seasons** (2010-2025)
2. Multi-select **teams**
3. Click a **`Get game data`** button
4. Have the add-in fetch hosted data files and **inject the filtered results into a new worksheet**

Assumption: by "nflstatsR", you mean data commonly accessed through the **nflverse** ecosystem. This approach avoids requiring end users to install R and avoids running your own API.

---

## 1) Recommended architecture

### Office Add-In + hosted data files

- Build a modern **Excel Office Add-In** using **Office.js**.
- Store the UI in a **task pane** with season and team multi-select controls.
- On button click, the add-in downloads one or more **hosted CSV/JSON/Parquet files**.
- The add-in filters the downloaded data in JavaScript.
- The add-in writes the filtered rows to a **new worksheet**.

This is the simplest deployment model if:

- the hosted files already contain the data shape you need
- the files are stable and publicly reachable
- the expected result size is still reasonable for browser-side filtering and Excel sheet writes

### What this approach is best for

- **Game-level data** where one row represents one game
- **Precomputed weekly or seasonal data** that can be filtered down client-side
- Moderate-size pulls such as a few seasons and a handful of teams

### Main trade-offs

- Your add-in becomes dependent on upstream file URLs and schemas.
- Large datasets can be slow to download, parse, filter, and write into Excel.
- Browser memory becomes a real constraint if you fetch very large season files or play-by-play tables.

---

## 2) Define the data target carefully

Before building the UI, decide what **"game data"** means.

Common interpretations:

1. **Game metadata**
   - one row per game
   - includes season, week, date, home team, away team, scores, venue, etc.
2. **Play-by-play**
   - many rows per game
   - includes play-level fields such as quarter, clock, down, distance, yards, and possession
3. **Weekly team or player summaries**
   - one row per team or player per game/week

Recommendation for the first version:

- Start with **game metadata** only.

Why:

- It maps cleanly to your current filters.
- It produces a manageable number of rows.
- It gives users an immediate win without the size and performance issues of play-by-play.

If you later add play-by-play, treat it as a separate action or advanced mode.

---

## 3) UI recommendations

### Task pane layout

- **Seasons**: checkbox list or multi-select dropdown for `2010` through `2025`
- **Teams**: multi-select from a fixed list of team abbreviations (`KC`, `BUF`, `PHI`, ...)
- **Include post-season**: checkbox (default checked)
- **Get game data** button
- Small **status area** for:
  - validating filters
  - downloading files
  - filtering rows
  - creating worksheet
  - success or error message

### UX behavior

- Disable the button while a request is in progress.
- Enforce a max runtime of ~5 minutes per click (abort + show an error if exceeded).
- Require at least one season and one team before enabling the button.
- If no rows match, still create a new worksheet (headers only) and show a "0 rows" message.
- If the expected result may be large, warn the user before download/write begins.

---

## 4) Hosted file strategy

### Prefer files that are already close to your target output

The add-in should avoid downloading huge raw datasets when a smaller hosted table would work.

Best case:

- one hosted file per season, or
- one hosted file per data type with a modest size, or
- files that already contain game-level data with stable columns

Less ideal:

- one massive all-seasons file
- raw play-by-play when the user only needs game metadata

### Recommended file formats

#### CSV

Best starting point for the MVP.

Pros:

- simple to fetch
- easy to parse with mature JavaScript libraries
- easy to inspect during debugging

Cons:

- larger download size than compressed columnar formats

#### JSON

Useful only if the hosted source already provides a stable JSON payload.

Pros:

- easy to consume
- natural for structured metadata

Cons:

- often larger than CSV
- can be slower or heavier for large tabular datasets

#### Parquet

Good later, not ideal for the first pass unless the size savings are critical.

Pros:

- smaller downloads
- good for analytical tables

Cons:

- requires a browser-compatible parquet reader
- adds complexity to the add-in

Recommendation:

- Start with **CSV** if the hosted files are available in that format.
- Move to **Parquet** only if file size becomes a real bottleneck.

---

## 5) Filtering model

### Season filter

If the hosted files are split by season:

- only download the selected seasons

If the hosted files are not split by season:

- fetch once, then filter rows where `season` is in the selected list

### Team filter

For game-level data, define a match as:

- `home_team` is selected, or
- `away_team` is selected

For other schemas, choose an explicit mapping and keep it consistent.

### Recommended semantics

Use **OR** logic for teams:

- if the user selects `KC` and `BUF`, return games involving either team

This matches user expectations better than requiring both teams in the same game unless you explicitly add a "matchup mode" later.

### Post-season toggle

- If **Include post-season** is checked (default), include both regular season and playoffs (based on `season_type` or equivalent field in the hosted data).
- If unchecked, filter to regular season only.

---

## 6) Worksheet injection recommendations

When the user clicks **`Get game data`**:

1. Validate that seasons and teams are selected.
2. Build the list of hosted files to fetch.
3. Download and parse them.
4. Filter rows in memory.
5. Create a new worksheet.
6. Write headers and data in batches.

Sheet behavior choices:

- Always create a new worksheet on every click (never update/overwrite a previous run).
- Create a single sheet containing all matching seasons from the current selection.

### Sheet naming

Use a predictable generated name, such as:

- `GameData_2020_2024_20260505_124500`

If multiple seasons are selected, shorten if needed:

- `GameData_4Seasons_20260505_124500`

### Write performance

- Write the full 2D array in chunks rather than cell-by-cell.
- Normalize values before writing:
  - dates as ISO strings or Excel-friendly date values
  - numeric fields as numbers
  - empty values as blank strings

### Table formatting

After writing the data:

- format it as an Excel table if feasible
- freeze the header row
- autofit columns selectively if the dataset is not huge
- apply basic type-friendly formatting when possible (dates as dates, numbers as numbers)

These small touches make the output much more usable.

---

## 7) Caching recommendations

Caching is important even without your own API.

### Browser-side caching

Use browser storage such as **IndexedDB** or a simple cache layer so that:

- season files already downloaded do not need to be fetched again immediately
- repeated queries feel fast

Cache key idea:

- `fileUrl + lastModifiedOrVersion`

### Why caching matters

Without caching, users who try several team combinations for the same season range will repeatedly download the same hosted files.

Recommendation:

- cache raw downloaded files locally in the add-in
- apply team filters against the cached copy

Selection persistence:

- Do not remember the user’s selected seasons/teams between sessions (reset to defaults when the add-in reloads).

---

## 8) Schema and data contract recommendations

Even though you are consuming hosted files directly, your add-in should define an internal schema and map external columns into it.

### Suggested internal columns for a game-level MVP

- `game_id`
- `season`
- `week`
- `game_date`
- `home_team`
- `away_team`
- `home_score`
- `away_score`
- `season_type`

### Why use an internal mapping layer

If the hosted file changes column names later, you only update one mapping function instead of changing:

- filter logic
- worksheet output logic
- validation rules

### Team identifier consistency

Use a single team identifier format in the UI and matching logic.

Recommendation:

- use standard team abbreviations in the UI
- map hosted file fields into those abbreviations if needed

---

## 9) MVP build order

1. Build the **task pane UI**
   - season multi-select
   - team multi-select
   - status text
   - `Get game data` button
2. Implement the **hosted file fetcher**
   - build file URL list from selected seasons
   - download and parse CSV
3. Implement the **client-side filter**
   - filter by selected seasons
   - filter by `home_team` / `away_team`
4. Implement the **worksheet writer**
   - create new sheet
   - write headers and rows
   - format as a table if practical
5. Add **caching**
   - reuse downloaded season files
6. Add **guardrails**
   - no-results message
   - large-result warning
   - better error handling

---

## 10) Risks to plan for

### Upstream schema changes

If hosted files change structure, the add-in can break.

Mitigation:

- centralize file parsing and column mapping
- validate expected columns before writing data

### Large downloads

If users select many seasons and the hosted files are large, the add-in may feel slow.

Mitigation:

- prefer season-specific files
- start with game-level data
- warn users before very large fetches

### Excel write limits and responsiveness

Even after filtering, writing a large result set can be slow.

Mitigation:

- batch writes
- avoid unnecessary formatting on huge outputs

---

## 11) Recommended MVP scope

For the first usable version, I would recommend:

- **Data type**: game metadata only
- **Format**: hosted CSV files
- **Filters**: seasons + teams
- **Output**: one new worksheet per request
- **Matching rule**: include any game where selected teams appear as home or away team
- **Post-season behavior**: include post-season by default via the `Include post-season` checkbox

This keeps the build small, understandable, and reliable.

---

## Behavior Decisions (from your inputs)

- Team filtering uses **OR logic** (match any selected team).
- All matching seasons are written into **one sheet** per click.
- Every click **always creates a new sheet**.
- **Include post-season** checkbox is present and **default checked**.
- Output data is **formatted** (Excel table, frozen header row, basic type formatting).
- If there are **no matches**, the add-in still creates an **empty worksheet** (headers only).
- Each run is capped at **no more than 5 minutes**.
- Teams are selected using **team abbreviations** from a **fixed list**.
- Seasons/teams lists are **fixed** (not dynamically generated at runtime).
- The add-in does **not remember selections between sessions**.

---
## Remaining open questions (only what’s not decided yet)

1. Which hosted dataset(s) / file URLs will represent “game data” (and what are the column names)?
2. For the initial MVP, do you want **game metadata only** (recommended) or also **play-by-play**?
3. Does the hosted “game metadata” include a reliable playoff indicator field (e.g., `season_type`) to drive the post-season toggle?

