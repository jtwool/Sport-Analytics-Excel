#!/usr/bin/env python3
"""Download NBA and MLB season datasets from Sports Reference into CSV files."""

from __future__ import annotations

import argparse
import re
import ssl
import time
import urllib.error
import urllib.request
from io import StringIO
from pathlib import Path

import pandas as pd

USER_AGENT = "SportAnalyticsDataBot/1.0 (educational; Sport-Analytics)"
REQUEST_DELAY_SEC = 30
DEFAULT_SEASONS = list(range(2010, 2026))

MLB_LEAGUE_URL = "https://www.baseball-reference.com/leagues/{league}/{year}.shtml"

TEAM_DATASETS = {
    "nba/team_totals",
    "mlb/team_batting",
    "mlb/team_pitching",
}

DATASETS = {
    "nba/player_totals": {
        "base": "https://www.basketball-reference.com/leagues/NBA_{year}_totals.html",
        "table_id": "totals_stats",
    },
    "nba/team_totals": {
        "base": "https://www.basketball-reference.com/leagues/NBA_{year}.html",
        "table_id": "totals-team",
    },
    "mlb/team_batting": {
        "base": "https://www.baseball-reference.com/leagues/majors/{year}.shtml",
        "table_id": "teams_standard_batting",
    },
    "mlb/team_pitching": {
        "base": "https://www.baseball-reference.com/leagues/majors/{year}.shtml",
        "table_id": "teams_standard_pitching",
    },
    "mlb/player_batting": {
        "base": "https://www.baseball-reference.com/leagues/majors/{year}-standard-batting.shtml",
        "table_id": "players_standard_batting",
    },
    "mlb/player_pitching": {
        "base": "https://www.baseball-reference.com/leagues/majors/{year}-standard-pitching.shtml",
        "table_id": "players_standard_pitching",
    },
}

SUMMARY_ROW_LABELS = {
    "league average",
    "mlb average",
    "al average",
    "nl average",
    "avg team",
    "average team",
}

ROOT = Path(__file__).resolve().parent.parent / "data" / "Sport-Analytics"


def normalize_team_label(value: object) -> str:
    text = str(value).strip()
    if text.lower() in ("", "nan", "none"):
        return ""
    return text.rstrip("*").strip()


def is_summary_team_label(label: str) -> bool:
    lowered = label.strip().lower()
    if not lowered or lowered == "tm":
        return True
    if lowered in SUMMARY_ROW_LABELS:
        return True
    return lowered.startswith(("league average", "mlb average", "al average", "nl average"))


def is_real_team_label(label: object) -> bool:
    text = normalize_team_label(label)
    return bool(text) and not is_summary_team_label(text)


def uncomment_html(html: str) -> str:
    """Sports Reference hides some tables inside HTML comments."""
    uncommented = re.sub(r"<!--\s*\n?<div", "<div", html)
    return re.sub(r"</div>\s*-->", "</div>", uncommented)


def fetch_html(url: str) -> str:
    print(f"Fetching {url}")
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(request, context=ctx, timeout=60) as response:
        html = response.read().decode("utf-8", errors="replace")
    print(f"Waiting {REQUEST_DELAY_SEC}s before next request...")
    time.sleep(REQUEST_DELAY_SEC)
    return html


def flatten_columns(columns: pd.Index) -> list[str]:
    if isinstance(columns, pd.MultiIndex):
        flat = []
        for col in columns:
            parts = [str(part) for part in col if str(part) not in ("", "nan", "None")]
            flat.append("_".join(parts))
        return flat
    return [str(col) for col in columns]


def clean_table(df: pd.DataFrame, season: int) -> pd.DataFrame:
    cleaned = df.copy().reset_index(drop=True)
    cleaned.columns = flatten_columns(cleaned.columns)

    # Drop repeated header rows that Sports Reference inserts mid-table.
    for col in cleaned.columns[:3]:
        series = cleaned[col].astype(str).str.strip()
        cleaned = cleaned.loc[~series.eq(col)].reset_index(drop=True)

    label_col = None
    for candidate in ("Player", "Team", "Tm"):
        if candidate in cleaned.columns:
            label_col = candidate
            break

    if label_col:
        labels = cleaned[label_col].astype(str).str.strip().str.lower()
        keep = labels.notna()
        keep &= ~labels.isin(SUMMARY_ROW_LABELS)
        keep &= ~labels.str.startswith("league average")
        keep &= ~labels.str.startswith("mlb average")
        cleaned = cleaned.loc[keep].reset_index(drop=True)

    cleaned.insert(0, "season", season)
    return cleaned.reset_index(drop=True)


def read_reference_table(html: str, table_id: str) -> pd.DataFrame:
    prepared = uncomment_html(html)
    tables = pd.read_html(StringIO(prepared), attrs={"id": table_id}, flavor="lxml")
    if not tables:
        raise ValueError(f"Table '{table_id}' not found")
    frame = tables[0].copy()
    frame.columns = flatten_columns(frame.columns)
    return frame


def parse_table(html: str, table_id: str, season: int) -> pd.DataFrame:
    return clean_table(read_reference_table(html, table_id), season)


def reorder_with_team_metadata(
    frame: pd.DataFrame,
    team_col: str,
    metadata_cols: list[str],
) -> pd.DataFrame:
    front = ["season", team_col]
    front.extend(col for col in metadata_cols if col in frame.columns)
    rest = [col for col in frame.columns if col not in front]
    return frame[front + rest]


def parse_nba_standings(html: str) -> pd.DataFrame:
    rows: list[pd.DataFrame] = []
    for table_id, conference in (
        ("confs_standings_E", "East"),
        ("confs_standings_W", "West"),
    ):
        try:
            standings = read_reference_table(html, table_id)
        except ValueError:
            continue

        team_col = standings.columns[0]
        rename_map = {team_col: "Team"}
        if "W" in standings.columns:
            rename_map["W"] = "wins"
        if "L" in standings.columns:
            rename_map["L"] = "losses"
        standings = standings.rename(columns=rename_map)
        if "Team" not in standings.columns:
            continue

        subset = standings.copy()
        subset["Team"] = subset["Team"].map(normalize_team_label)
        subset = subset.loc[subset["Team"].map(is_real_team_label)]
        subset["conference"] = conference
        keep_cols = ["Team", "conference"]
        keep_cols.extend(col for col in ("wins", "losses") if col in subset.columns)
        rows.append(subset[keep_cols])

    if not rows:
        return pd.DataFrame(columns=["Team", "conference", "wins", "losses"])

    combined = pd.concat(rows, ignore_index=True)
    return combined.drop_duplicates(subset=["Team"], keep="first")


def enrich_nba_team_totals(frame: pd.DataFrame, html: str) -> pd.DataFrame:
    standings = parse_nba_standings(html)
    if standings.empty or "Team" not in frame.columns:
        return frame

    enriched = frame.copy()
    enriched["_team_key"] = enriched["Team"].map(normalize_team_label)
    enriched = enriched.merge(standings, left_on="_team_key", right_on="Team", how="left")
    enriched = enriched.drop(columns=["_team_key", "Team_y"], errors="ignore")
    enriched = enriched.rename(columns={"Team_x": "Team"})
    return reorder_with_team_metadata(enriched, "Team", ["conference", "wins", "losses"])


def build_mlb_league_map(season: int, html_cache: dict[str, str]) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for league in ("AL", "NL"):
        url = MLB_LEAGUE_URL.format(league=league, year=season)
        if url not in html_cache:
            html_cache[url] = fetch_html(url)
        teams = read_reference_table(html_cache[url], "teams_standard_batting")
        for team_name in teams["Tm"]:
            label = normalize_team_label(team_name)
            if is_real_team_label(team_name):
                mapping[label] = league
    return mapping


def parse_mlb_team_records(html: str) -> pd.DataFrame:
    pitching = read_reference_table(html, "teams_standard_pitching")
    records = pitching[["Tm", "W", "L"]].copy()
    records["Tm"] = records["Tm"].map(normalize_team_label)
    records = records.loc[records["Tm"].map(is_real_team_label)]
    return records.rename(columns={"Tm": "Team", "W": "wins", "L": "losses"})


def enrich_mlb_team_batting(
    frame: pd.DataFrame,
    html: str,
    league_map: dict[str, str],
) -> pd.DataFrame:
    if "Tm" not in frame.columns:
        return frame

    enriched = frame.copy()
    enriched["_team_key"] = enriched["Tm"].map(normalize_team_label)
    enriched["league"] = enriched["_team_key"].map(league_map)

    records = parse_mlb_team_records(html)
    enriched = enriched.merge(records, left_on="_team_key", right_on="Team", how="left")
    enriched = enriched.drop(columns=["_team_key", "Team"], errors="ignore")
    return reorder_with_team_metadata(enriched, "Tm", ["league", "wins", "losses"])


def enrich_mlb_team_pitching(frame: pd.DataFrame, league_map: dict[str, str]) -> pd.DataFrame:
    if "Tm" not in frame.columns:
        return frame

    enriched = frame.copy()
    enriched["_team_key"] = enriched["Tm"].map(normalize_team_label)
    enriched["league"] = enriched["_team_key"].map(league_map)
    enriched = enriched.drop(columns=["_team_key"], errors="ignore")

    if "W" in enriched.columns and "wins" not in enriched.columns:
        enriched = enriched.rename(columns={"W": "wins"})
    if "L" in enriched.columns and "losses" not in enriched.columns:
        enriched = enriched.rename(columns={"L": "losses"})

    return reorder_with_team_metadata(enriched, "Tm", ["league", "wins", "losses"])


def enrich_team_dataset(
    frame: pd.DataFrame,
    dataset_key: str,
    season: int,
    html_cache: dict[str, str],
    page_html: str,
) -> pd.DataFrame:
    if dataset_key == "nba/team_totals":
        return enrich_nba_team_totals(frame, page_html)
    if dataset_key == "mlb/team_batting":
        league_map = build_mlb_league_map(season, html_cache)
        return enrich_mlb_team_batting(frame, page_html, league_map)
    if dataset_key == "mlb/team_pitching":
        league_map = build_mlb_league_map(season, html_cache)
        return enrich_mlb_team_pitching(frame, league_map)
    return frame


def write_dataset(
    dataset_key: str,
    season: int,
    html_cache: dict[str, str],
    out_dir: Path,
    *,
    skip_existing: bool,
) -> Path | None:
    out_path = out_dir / dataset_key / f"{season}.csv"
    if skip_existing and out_path.exists():
        print(f"Skipping {out_path} (already exists)")
        return None

    config = DATASETS[dataset_key]
    url = config["base"].format(year=season)
    if url not in html_cache:
        html_cache[url] = fetch_html(url)
    page_html = html_cache[url]
    frame = parse_table(page_html, config["table_id"], season)
    if dataset_key in TEAM_DATASETS:
        frame = enrich_team_dataset(frame, dataset_key, season, html_cache, page_html)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    frame.to_csv(out_path, index=False)
    return out_path


def download_seasons(
    seasons: list[int],
    datasets: list[str] | None = None,
    out_dir: Path = ROOT,
    *,
    skip_existing: bool = True,
) -> list[Path]:
    selected = datasets or list(DATASETS.keys())
    written: list[Path] = []
    html_cache: dict[str, str] = {}

    for season in seasons:
        for dataset_key in selected:
            path = write_dataset(
                dataset_key,
                season,
                html_cache,
                out_dir,
                skip_existing=skip_existing,
            )
            if path is None:
                continue
            written.append(path)
            print(f"Wrote {path} ({path.stat().st_size:,} bytes)")
    return written


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--seasons",
        nargs="*",
        type=int,
        default=DEFAULT_SEASONS,
        help="Season years to download (default: 2010-2025)",
    )
    parser.add_argument(
        "--datasets",
        nargs="*",
        choices=sorted(DATASETS.keys()),
        help="Subset of datasets to download (default: all six)",
    )
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=ROOT,
        help="Output directory root (default: ../data)",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Re-download even when the CSV already exists",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    seasons = sorted(set(args.seasons))
    try:
        written = download_seasons(
            seasons,
            args.datasets,
            args.out_dir.resolve(),
            skip_existing=not args.force,
        )
        print(f"Done. Wrote {len(written)} file(s).")
    except urllib.error.HTTPError as exc:
        raise SystemExit(f"HTTP error {exc.code} for {exc.url}") from exc
    except urllib.error.URLError as exc:
        raise SystemExit(f"Network error: {exc.reason}") from exc


if __name__ == "__main__":
    main()
