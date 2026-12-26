# Ratings Tab — Design & Decisions

Implementation spec for the **Ratings** tab in the Sport Analytics Excel add-in. Source requirements: [`rankings-ratings.md`](./rankings-ratings.md).

**Status:** All design questions resolved — ready to implement.

---

## 1. Spec summary

Two rating systems, one shared tab:

### Elo

- Input: game list with home/away columns and outcomes via score columns or a single outcome column.
- User specifies **K** (default **32**).
- Optional starting-ratings range (entity + rating).

### PageRank

- Same game-list input as Elo (not a pre-built matrix).
- Loser gives rating mass to winner; draws transfer nothing.
- User specifies **iterations** (default **10**).
- Optional edge weight by score margin (only when score columns exist).

---

## 2. Patterns to follow

| Pattern | Recommendation |
|--------|----------------|
| Tab + `#tab-ratings` panel | Match existing tab structure in `taskpane.html` |
| Method dropdown (`Elo` / `PageRank`) | Match Player Projections |
| Input range + **Use selection** | Game list + optional starting ratings |
| **First row is header** checkbox | Shared by game list and starting-ratings range |
| Run → preview → export | Preview top 10; two export buttons always enabled after successful run |
| `#ratings-status` with `aria-live="polite"` | Plain-English messages |
| Logic in `ratings.js` | Wiring in `taskpane.js` |
| Flexible `COLUMN_CANDIDATES` | home, away, scores, outcome, sort columns |
| Timestamped worksheets | `Elo_*`, `EloHistory_*`, `PageRank_*`, `PageRankHistory_*` |

---

## 3. Architecture

```
taskpane.html    Ratings tab UI
taskpane.js      Excel I/O, preview, export handlers
ratings.js       parseGameTable(), runElo(), runPageRank(), buildExportRows()
```

### Input columns (game list)

| Role | Example headers | Notes |
|------|-----------------|-------|
| `home` | `home`, `home_team` | Required; label is an input artifact only — no home-field algorithm |
| `away` | `away`, `away_team` | Required |
| `home_score` | `home_score`, `home_pts` | Used when score mode active |
| `away_score` | `away_score`, `away_pts` | Used when score mode active |
| `outcome` | `outcome`, `result` | `1` = home win, `-1` = away win, `0` = draw |
| `sort_date` | `date`, `gameday` | Auto-detect for ordering |
| `sort_num` | `week`, `game_num` | Auto-detect; **wins over date** if both exist |

**Outcome mode:** prefer scores when both score columns are numeric; otherwise use outcome column. Error if neither works.

**Home/away semantics (Q28–Q29):** columns may be labeled home/away, but algorithms treat sides symmetrically (no home-field advantage). Outcome `1 / -1 / 0` = home / away / draw.

### Starting ratings (optional)

Two columns: entity name + rating. Same **First row is header** checkbox as the game list.

| Scenario | Starting value |
|----------|----------------|
| No range provided | **1500** for all entities (Elo and PageRank) |
| Range provided, entity listed | Use listed rating |
| Range provided, entity missing | **25th percentile** of listed ratings if ≥10 listed; otherwise **1200** |

Entity matching: **trim whitespace + exact case** (Q39). Warn if similar-looking duplicate names appear (Q40).

### Game ordering (Q4, Q30)

1. If `game_num` column detected → sort ascending by `game_num`.
2. Else if `date` or `gameday` detected → sort ascending by date.
3. Else → sheet row order (top to bottom).

If both `game_num` and date columns exist, **`game_num` wins**.

---

## 4. UI layout

```
[Ratings tab]

  Input range (game list)              [Use selection]
  [ ] First row is header

  Method: [ Elo | PageRank ]

  K: [ 32 ]                            (Elo only)
  Starting ratings (optional)          [Use selection]

  Iterations: [ 10 ]                   (PageRank only)
  [ ] Weight edges by score margin     (PageRank only; disabled without scores)

  [ Run ratings ]

  Preview: top 10 (Rank | Entity | Rating | W | L | D)
  Note below preview if total entities > 10

  [ Export rankings ]                  (always enabled after successful run)
  [ Export history ]                   (always enabled after successful run)

  Status: Ready.
```

No example-dataset links in the tab description (Q21). Dangling-node boost fixed on, not exposed (Q9).

---

## 5. Elo

### Formula

Reference: `data/Sport-Analytics/09/eloRating.r`

```javascript
expected(A, B) = 1 / (1 + 10^((B - A) / 400))
```

**Win:** winner gets `K * (1 - expected(winner, loser))`; loser loses the same amount.

**Draw (Q1, Q33):** both sides use `actual = 0.5`:

```javascript
R_A += K * (0.5 - expected(R_A, R_B))
R_B += K * (0.5 - expected(R_B, R_A))
```

### Processing

1. Parse and sort games (§3).
2. Assign starting ratings (§3).
3. Process games sequentially; update W-L-D counts.
4. Sort by final rating descending; assign **competition ranks** (Q37): 1, 2, 2, 4 for ties.

### History (Q34–Q35)

One row **per team per game**. Suggested columns:

| Game # | Sort key | Entity | Opponent | Result | Pre-rating | Post-rating | Δ |

Export sheet: `EloHistory_{timestamp}`.

---

## 6. PageRank

### Reference

Port `data/Sport-Analytics/09/pageRank.r` with `boost = true` (fixed, not exposed).

### Matrix construction (Q41)

- `V[loser, winner] += weight` (loser row → winner column).
- **Draw:** no edge (Q6).
- **Weight = 1** per win (default), or **`|home_score − away_score|`** when margin checkbox on (Q31–Q32). Margin option only available when score columns drive outcomes.

### Processing

1. Parse games; build entity index (order of first appearance).
2. Build matrix from all games.
3. Initialize rating vector from starting-ratings rules (§3).
4. Run PageRank for N iterations.
5. Competition ranking on final ratings (Q37).

### History (Q34–Q35)

Provide history for PageRank as well. After each game in sorted order:

1. Add that game's edge(s) to the cumulative matrix.
2. Re-run PageRank for N iterations on the matrix so far.
3. Record **one row per team** with post-game rating for that game.

Export sheet: `PageRankHistory_{timestamp}`.

---

## 7. Export

### Rankings sheet (Q18, Q19, Q20, Q36, Q43)

Sheet name: `Elo_{timestamp}` or `PageRank_{timestamp}`.

**Metadata block** (plain English): method, K or iterations, margin mode, default start rule, games processed, skipped rows, warnings.

**Table:**

| Rank | Entity | Rating | Wins | Losses | Draws | Games |

- **Rank** = competition rank (1…N).
- **Rating** = Elo or PageRank value (not the rank repeated).

### History sheet (Q38)

Separate button, separate sheet. Both export buttons **always enabled** after a successful run (even if user re-exports without re-running).

### Preview (Q44)

Always show top **10** entities. If more exist, show note: e.g. *Showing 10 of 32 teams.*

---

## 8. Validation & warnings

Plain-English, non-technical wording (Q43, polish notes):

- Fail: empty range, missing home/away, no usable outcome columns, invalid K/iterations.
- Warn: skipped blank rows, duplicate game rows, starting-rating entities not in games, possible duplicate entity spellings.
- Warn at **10,000+ games** (no hard cap) (Q25).
- Prefer scores when both scores and outcome column exist (Q12).
- Outcome column accepts **numeric `1 / -1 / 0` only** (Q13).

Numerical output should **match R reference** on shared test cases (Q22). Fully generic — no sport-specific handling (Q24).

---

## 9. Resolved decisions (Q1–Q44)

### Round 1 (Q1–Q25)

| # | Decision |
|---|----------|
| Q1 | Draw: `actual = 0.5` for both teams |
| Q2 | Default start: **1500** when no range |
| Q3 | Default K: **32** |
| Q4 | Row order, or auto-sort by detected date/number column |
| Q5 | No home-field advantage parameter |
| Q6 | PageRank draws: zero transfer |
| Q7 | Checkbox: 1 per win vs weight by margin |
| Q8 | Iterations exposed; default **10** |
| Q9 | Dangling-node boost fixed on; not in UI |
| Q10 | Same optional starting-ratings range as Elo |
| Q11 | Raw ratings only (no scaled projection column) |
| Q12 | Prefer scores if both score and outcome columns exist |
| Q13 | Outcome: `1 / -1 / 0` only |
| Q14 | Starting range: two columns with header |
| Q15 | Trim + exact case match |
| Q16 | Home/away labels are input artifacts; no algorithmic home recognition |
| Q17 | Preview top **10** |
| Q18 | Full rankings export + separate history export |
| Q19 | Include W-L-D and games |
| Q20 | Sheet prefixes with timestamp |
| Q21 | No example-data links in tab |
| Q22 | Match R numerically |
| Q23 | Both methods in one dropdown |
| Q24 | Fully generic |
| Q25 | Warn at 10,000+ games; no max |

### Round 2 (Q26–Q44)

| # | Decision |
|---|----------|
| Q26 | PageRank default start (no range): **1500** |
| Q27 | Partial starting range: missing entities → **25th percentile** if ≥10 ratings listed; otherwise **1200** |
| Q28 | **(A)** home/away column names OK; algorithms symmetric |
| Q29 | Outcome still `1 / -1 / 0` for home / away / draw |
| Q30 | Sort headers: `date`, `gameday`, `week`, `game_num`; if both date and num, use **`game_num`** |
| Q31 | Margin weight = **point delta** (`\|home_score − away_score\|`) |
| Q32 | Margin checkbox disabled/hidden without score columns |
| Q33 | Draw formula confirmed (§5) |
| Q34 | History export for **both** Elo and PageRank |
| Q35 | History: **one row per team per game** |
| Q36 | Rankings columns confirmed (§7) |
| Q37 | **Competition ranking** for ties |
| Q38 | Both export buttons always enabled after run; two sheets |
| Q39 | **Trim + exact case** |
| Q40 | Plain-English warning for likely duplicate names OK |
| Q41 | Matrix: `V[loser, winner] += weight` |
| Q42 | Same header checkbox for starting-ratings range |
| Q43 | Parameter metadata block on rankings export |
| Q44 | Top 10 preview + count note when N > 10 |

---

## 10. Implementation order

1. `ratings.js` — `parseGameTable()`, sort, W-L-D, starting-rating resolution (incl. 25th percentile).
2. `runElo()` + Elo history snapshots.
3. `runPageRank()` + incremental history (re-run after each game).
4. Ratings tab UI + preview.
5. Export rankings + export history.
6. Polish — plain-English warnings, metadata block, 10k game warning.

---

## 11. Test cases

1. **Elo — 3 teams, 4 games**, K=32, start 1500, no draws → compare to R.
2. **Elo — one draw** → verify 0.5 update (Q33).
3. **PageRank — 3-team cycle** → compare to R matrix on same edges.
4. **nflverse columns** from Games tab export.
5. **Partial starting range** → missing entities at 25th percentile of provided values.
6. **Sort** — `game_num` overrides `gameday` when both present.
7. **Margin edges** — weight equals score delta; disabled without scores.
8. **Competition ranks** — two tied ratings get same rank, next rank skips.
9. **History** — row count = 2 × number of games (one per team per game).

---

## 12. Open questions

None. Proceed to implementation.
