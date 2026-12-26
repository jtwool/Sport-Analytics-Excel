#!/usr/bin/env python3
"""Download NBA, NHL, and EPL game results into hosted CSV files."""

from __future__ import annotations

import argparse
import csv
import gzip
import re
import ssl
import sys
import time
import urllib.error
import urllib.request
from dataclasses import dataclass
from datetime import datetime
from io import StringIO
from pathlib import Path

import pandas as pd
from bs4 import BeautifulSoup

from urllib.parse import urlparse

USER_AGENT = (
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/121.0.0.0 Safari/537.36"
)
DEFAULT_REQUEST_DELAY_SEC = 31
REQUEST_DELAY_SEC = DEFAULT_REQUEST_DELAY_SEC
DEFAULT_SEASONS = list(range(2010, 2026))

LEAGUE_ORDER = ["nhl", "epl", "nba"]


def order_leagues(leagues: list[str]) -> list[str]:
    selected = set(leagues)
    ordered = [league for league in LEAGUE_ORDER if league in selected]
    ordered.extend(league for league in leagues if league not in LEAGUE_ORDER)
    return ordered


NBA_SCHEDULE_MONTHS = [
    "october",
    "november",
    "december",
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
]

ROOT = Path(__file__).resolve().parent.parent / "data" / "Sport-Analytics"

OUTPUT_COLUMNS = [
    "game_id",
    "season",
    "week",
    "game_date",
    "home_team",
    "away_team",
    "home_score",
    "away_score",
    "season_type",
    "game_num",
]

EPL_TEAM_NAMES = {
    "Arsenal": "Arsenal",
    "Aston Villa": "Aston Villa",
    "Barnsley": "Barnsley",
    "Birmingham": "Birmingham City",
    "Blackburn": "Blackburn Rovers",
    "Blackpool": "Blackpool",
    "Bolton": "Bolton Wanderers",
    "Bournemouth": "AFC Bournemouth",
    "Bradford": "Bradford City",
    "Brentford": "Brentford",
    "Brighton": "Brighton & Hove Albion",
    "Burnley": "Burnley",
    "Cardiff": "Cardiff City",
    "Charlton": "Charlton Athletic",
    "Chelsea": "Chelsea",
    "Coventry": "Coventry City",
    "Crystal Palace": "Crystal Palace",
    "Derby": "Derby County",
    "Everton": "Everton",
    "Fulham": "Fulham",
    "Huddersfield": "Huddersfield Town",
    "Hull": "Hull City",
    "Ipswich": "Ipswich Town",
    "Leeds": "Leeds United",
    "Leicester": "Leicester City",
    "Liverpool": "Liverpool",
    "Luton": "Luton Town",
    "Man City": "Manchester City",
    "Man United": "Manchester United",
    "Middlesbrough": "Middlesbrough",
    "Newcastle": "Newcastle United",
    "Norwich": "Norwich City",
    "Nott'm Forest": "Nottingham Forest",
    "Portsmouth": "Portsmouth",
    "QPR": "Queens Park Rangers",
    "Reading": "Reading",
    "Sheffield United": "Sheffield United",
    "Sheffield Weds": "Sheffield Wednesday",
    "Southampton": "Southampton",
    "Stoke": "Stoke City",
    "Sunderland": "Sunderland",
    "Swansea": "Swansea City",
    "Tottenham": "Tottenham Hotspur",
    "Watford": "Watford",
    "West Brom": "West Bromwich Albion",
    "West Ham": "West Ham United",
    "Wigan": "Wigan Athletic",
    "Wolves": "Wolverhampton Wanderers",
}


@dataclass
class GameRow:
    game_id: str
    season: int
    game_date: str
    home_team: str
    away_team: str
    home_score: int
    away_score: int
    season_type: str
    week: str = ""

    def to_dict(self) -> dict[str, object]:
        return {
            "game_id": self.game_id,
            "season": self.season,
            "week": self.week,
            "game_date": self.game_date,
            "home_team": self.home_team,
            "away_team": self.away_team,
            "home_score": self.home_score,
            "away_score": self.away_score,
            "season_type": self.season_type,
            "game_num": "",
        }


class Progress:
    def __init__(self, total: int) -> None:
        self.total = total
        self.completed = 0
        self.started = time.time()

    def step(self, message: str) -> None:
        self.completed += 1
        elapsed = time.time() - self.started
        rate = elapsed / self.completed if self.completed else 0
        remaining = rate * (self.total - self.completed)
        print(
            f"[{self.completed}/{self.total}] {message} "
            f"(elapsed {format_duration(elapsed)}, "
            f"eta {format_duration(remaining)})",
            flush=True,
        )


def format_duration(seconds: float) -> str:
    seconds = max(0, int(seconds))
    hours, rem = divmod(seconds, 3600)
    minutes, secs = divmod(rem, 60)
    if hours:
        return f"{hours}h {minutes}m {secs}s"
    if minutes:
        return f"{minutes}m {secs}s"
    return f"{secs}s"


def uncomment_html(html: str) -> str:
    html = re.sub(r"<!--\s*\n?<div", "<div", html)
    return re.sub(r"</div>\s*-->", "</div>", html)


def browser_headers(url: str) -> dict[str, str]:
    parsed = urlparse(url)
    origin = f"{parsed.scheme}://{parsed.netloc}"
    return {
        "User-Agent": USER_AGENT,
        "Accept": (
            "text/html,application/xhtml+xml,application/xml;q=0.9,"
            "image/avif,image/webp,image/apng,*/*;q=0.8"
        ),
        "Accept-Language": "en-US,en;q=0.9",
        "Accept-Encoding": "gzip, deflate",
        "Connection": "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "same-origin",
        "Sec-Fetch-User": "?1",
        "Referer": f"{origin}/",
    }


def build_request(url: str) -> urllib.request.Request:
    return urllib.request.Request(url, headers=browser_headers(url))


def read_http_body(response: object) -> str:
    """Decode response bytes, decompressing gzip when needed."""
    raw = response.read()
    encoding = response.headers.get("Content-Encoding", "").lower()
    if encoding == "gzip":
        raw = gzip.decompress(raw)
    elif encoding == "deflate":
        import zlib

        raw = zlib.decompress(raw)
    return raw.decode("utf-8", errors="replace")


def fetch_html(url: str, *, delay: bool = True) -> str:
    print(f"Fetching {url}", flush=True)
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    request = build_request(url)

    for attempt in range(1, 4):
        try:
            with urllib.request.urlopen(request, context=ctx, timeout=90) as response:
                html = read_http_body(response)
            break
        except urllib.error.HTTPError as exc:
            if exc.code in {429, 503} and attempt < 3:
                wait = REQUEST_DELAY_SEC * attempt * 2
                print(
                    f"HTTP {exc.code} for {url}; retrying in {wait}s "
                    f"(attempt {attempt}/3)...",
                    flush=True,
                )
                time.sleep(wait)
                continue
            raise

    if delay:
        print(f"Waiting {REQUEST_DELAY_SEC}s before next request...", flush=True)
        time.sleep(REQUEST_DELAY_SEC)
    return html


def parse_score(value: str) -> int | None:
    text = str(value).strip()
    if not text or text.lower() in {"nan", "none"}:
        return None
    match = re.search(r"\d+", text)
    return int(match.group()) if match else None


def parse_nba_date(value: str, season: int | None = None) -> str:
    text = value.strip()
    for fmt in ("%a, %b %d, %Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    if season is not None:
        for fmt in ("%a, %B %d", "%B %d", "%a, %b %d", "%b %d"):
            try:
                parsed = datetime.strptime(text, fmt).replace(year=season)
                return parsed.strftime("%Y-%m-%d")
            except ValueError:
                continue
    raise ValueError(f"Unrecognized NBA date: {value!r}")


def parse_epl_date(value: str) -> str:
    text = value.strip()
    for fmt in ("%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    raise ValueError(f"Unrecognized EPL date: {value!r}")


def normalize_epl_team(name: str) -> str:
    text = name.strip()
    return EPL_TEAM_NAMES.get(text, text)


def nba_month_url(season: int, month: str) -> str:
    return (
        "https://www.basketball-reference.com/leagues/"
        f"NBA_{season}_games-{month}.html"
    )


def fetch_html_optional(url: str) -> str | None:
    """Fetch a page, waiting after each attempt; return None on 404."""
    print(f"Fetching {url}", flush=True)
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    request = build_request(url)

    html: str | None = None
    for attempt in range(1, 4):
        try:
            with urllib.request.urlopen(request, context=ctx, timeout=90) as response:
                html = read_http_body(response)
            break
        except urllib.error.HTTPError as exc:
            if exc.code == 404:
                print(f"No page at {url} (404), skipping.", flush=True)
                html = None
                break
            if exc.code in {429, 503} and attempt < 3:
                wait = REQUEST_DELAY_SEC * attempt * 2
                print(
                    f"HTTP {exc.code} for {url}; retrying in {wait}s "
                    f"(attempt {attempt}/3)...",
                    flush=True,
                )
                time.sleep(wait)
                continue
            raise

    print(f"Waiting {REQUEST_DELAY_SEC}s before next request...", flush=True)
    time.sleep(REQUEST_DELAY_SEC)
    return html


def parse_nba_schedule_page(html: str, season: int, season_type: str = "REG") -> list[GameRow]:
    soup = BeautifulSoup(uncomment_html(html), "lxml")
    games: list[GameRow] = []

    for row in soup.find_all("tr"):
        visitor_cell = row.find(attrs={"data-stat": "visitor_team_name"})
        home_cell = row.find(attrs={"data-stat": "home_team_name"})
        visitor_pts = row.find(attrs={"data-stat": "visitor_pts"})
        home_pts = row.find(attrs={"data-stat": "home_pts"})
        date_cell = row.find(attrs={"data-stat": "date_game"})
        if not all([visitor_cell, home_cell, visitor_pts, home_pts, date_cell]):
            continue

        away_score = parse_score(visitor_pts.get_text())
        home_score = parse_score(home_pts.get_text())
        if away_score is None or home_score is None:
            continue

        away_team = visitor_cell.get_text(strip=True)
        home_team = home_cell.get_text(strip=True)
        game_date = parse_nba_date(date_cell.get_text())

        game_id = ""
        box_link = row.find("td", attrs={"data-stat": "box_score_text"})
        if box_link:
            anchor = box_link.find("a", href=True)
            if anchor:
                slug = anchor["href"].rstrip("/").split("/")[-1].replace(".html", "")
                game_id = f"nba-{slug}"

        if not game_id:
            game_id = (
                f"nba-{season}-{season_type}-"
                f"{game_date}-{home_team}-{away_team}".lower().replace(" ", "-")
            )

        games.append(
            GameRow(
                game_id=game_id,
                season=season,
                game_date=game_date,
                home_team=home_team,
                away_team=away_team,
                home_score=home_score,
                away_score=away_score,
                season_type=season_type,
            )
        )
    return games


def parse_nba_playoffs(html: str, season: int) -> list[GameRow]:
    soup = BeautifulSoup(uncomment_html(html), "lxml")
    games: list[GameRow] = []
    seen: set[str] = set()

    for table in soup.find_all("table"):
        for row in table.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if len(cells) < 6:
                continue
            texts = [cell.get_text(strip=True) for cell in cells]
            if not texts[0].startswith("Game"):
                continue

            date_str = texts[1]
            away_team = texts[2]
            away_score = parse_score(texts[3])
            home_text = texts[4]
            home_score = parse_score(texts[5])
            if away_score is None or home_score is None:
                continue
            if not home_text.startswith("@"):
                continue

            home_team = home_text.lstrip("@ ").strip()
            game_date = parse_nba_date(date_str, season)
            game_id = (
                f"nba-{season}-POST-{game_date}-"
                f"{home_team}-{away_team}".lower().replace(" ", "-")
            )
            if game_id in seen:
                continue
            seen.add(game_id)
            games.append(
                GameRow(
                    game_id=game_id,
                    season=season,
                    game_date=game_date,
                    home_team=home_team,
                    away_team=away_team,
                    home_score=home_score,
                    away_score=away_score,
                    season_type="POST",
                )
            )
    return games


def parse_nhl_table(soup: BeautifulSoup, table_id: str, season: int, season_type: str) -> list[GameRow]:
    table = soup.find("table", id=table_id)
    if not table:
        return []

    games: list[GameRow] = []
    for row in table.find_all("tr"):
        visitor_cell = row.find("td", attrs={"data-stat": "visitor_team_name"})
        home_cell = row.find("td", attrs={"data-stat": "home_team_name"})
        visitor_goals = row.find("td", attrs={"data-stat": "visitor_goals"})
        home_goals = row.find("td", attrs={"data-stat": "home_goals"})
        date_cell = row.find(attrs={"data-stat": "date_game"})
        if not all([visitor_cell, home_cell, visitor_goals, home_goals, date_cell]):
            continue

        away_score = parse_score(visitor_goals.get_text())
        home_score = parse_score(home_goals.get_text())
        if away_score is None or home_score is None:
            continue

        away_team = visitor_cell.get_text(strip=True)
        home_team = home_cell.get_text(strip=True)
        game_date = date_cell.get_text(strip=True)
        if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", game_date):
            game_date = parse_nba_date(game_date)

        game_id = (
            f"nhl-{season}-{season_type}-{game_date}-"
            f"{home_team}-{away_team}".lower().replace(" ", "-").replace(".", "")
        )
        games.append(
            GameRow(
                game_id=game_id,
                season=season,
                game_date=game_date,
                home_team=home_team,
                away_team=away_team,
                home_score=home_score,
                away_score=away_score,
                season_type=season_type,
            )
        )
    return games


def epl_csv_url(season: int) -> str:
    start = (season - 1) % 100
    end = season % 100
    return f"https://www.football-data.co.uk/mmz4281/{start:02d}{end:02d}/E0.csv"


def parse_epl_season(season: int) -> list[GameRow]:
    url = epl_csv_url(season)
    print(f"Fetching {url}", flush=True)
    ctx = ssl.create_default_context()
    ctx.check_hostname = False
    ctx.verify_mode = ssl.CERT_NONE
    request = build_request(url)
    try:
        with urllib.request.urlopen(request, context=ctx, timeout=90) as response:
            payload = read_http_body(response)
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            print(f"No EPL data for season {season} at {url}", flush=True)
            return []
        raise
    print(f"Waiting {REQUEST_DELAY_SEC}s before next request...", flush=True)
    time.sleep(REQUEST_DELAY_SEC)

    reader = csv.DictReader(StringIO(payload))
    games: list[GameRow] = []
    for index, row in enumerate(reader, start=1):
        home_score = parse_score(row.get("FTHG", ""))
        away_score = parse_score(row.get("FTAG", ""))
        if home_score is None or away_score is None:
            continue
        home_team = normalize_epl_team(row.get("HomeTeam", ""))
        away_team = normalize_epl_team(row.get("AwayTeam", ""))
        game_date = parse_epl_date(row.get("Date", ""))
        game_id = f"epl-{season}-REG-{index:04d}"
        games.append(
            GameRow(
                game_id=game_id,
                season=season,
                game_date=game_date,
                home_team=home_team,
                away_team=away_team,
                home_score=home_score,
                away_score=away_score,
                season_type="REG",
            )
        )
    return games


def finalize_games(games: list[GameRow]) -> pd.DataFrame:
    if not games:
        return pd.DataFrame(columns=OUTPUT_COLUMNS)

    deduped: dict[str, GameRow] = {}
    for game in games:
        deduped[game.game_id] = game

    ordered = sorted(
        deduped.values(),
        key=lambda game: (game.game_date, game.home_team, game.away_team),
    )
    rows: list[dict[str, object]] = []
    for index, game in enumerate(ordered, start=1):
        record = game.to_dict()
        record["game_num"] = index
        rows.append(record)
    return pd.DataFrame(rows, columns=OUTPUT_COLUMNS)


def write_games(league: str, season: int, frame: pd.DataFrame, out_dir: Path) -> Path:
    out_path = out_dir / league / "games" / f"{season}.csv"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    frame.to_csv(out_path, index=False)
    return out_path


def download_nhl_season(
    season: int,
    html_cache: dict[str, str],
    out_dir: Path,
    *,
    skip_existing: bool,
) -> Path | None:
    out_path = out_dir / "nhl" / "games" / f"{season}.csv"
    if skip_existing and out_path.exists():
        print(f"Skipping {out_path} (already exists)", flush=True)
        return None

    url = f"https://www.hockey-reference.com/leagues/NHL_{season}_games.html"
    html = html_cache.get(url)
    if html is None:
        html = fetch_html(url)
        html_cache[url] = html
    soup = BeautifulSoup(uncomment_html(html), "lxml")
    games = parse_nhl_table(soup, "games", season, "REG")
    games.extend(parse_nhl_table(soup, "games_playoffs", season, "POST"))
    frame = finalize_games(games)
    out_path = write_games("nhl", season, frame, out_dir)
    print(
        f"Wrote {out_path} ({len(frame)} games, {out_path.stat().st_size:,} bytes)",
        flush=True,
    )
    return out_path


def download_nba_season(
    season: int,
    html_cache: dict[str, str],
    out_dir: Path,
    *,
    skip_existing: bool,
) -> Path | None:
    out_path = out_dir / "nba" / "games" / f"{season}.csv"
    if skip_existing and out_path.exists():
        print(f"Skipping {out_path} (already exists)", flush=True)
        return None

    games: list[GameRow] = []
    for month in NBA_SCHEDULE_MONTHS:
        month_url = nba_month_url(season, month)
        html = html_cache.get(month_url)
        if html is None:
            html = fetch_html_optional(month_url)
            if html is not None:
                html_cache[month_url] = html
        if html is None:
            continue
        month_games = parse_nba_schedule_page(html, season, "REG")
        print(f"  {month}: {len(month_games)} games", flush=True)
        games.extend(month_games)

    playoffs_url = f"https://www.basketball-reference.com/playoffs/NBA_{season}.html"
    playoffs_html = html_cache.get(playoffs_url)
    if playoffs_html is None:
        playoffs_html = fetch_html(playoffs_url)
        html_cache[playoffs_url] = playoffs_html
    games.extend(parse_nba_playoffs(playoffs_html, season))

    frame = finalize_games(games)
    out_path = write_games("nba", season, frame, out_dir)
    print(
        f"Wrote {out_path} ({len(frame)} games, {out_path.stat().st_size:,} bytes)",
        flush=True,
    )
    return out_path


def download_epl_season(
    season: int,
    out_dir: Path,
    *,
    skip_existing: bool,
) -> Path | None:
    out_path = out_dir / "epl" / "games" / f"{season}.csv"
    if skip_existing and out_path.exists():
        print(f"Skipping {out_path} (already exists)", flush=True)
        return None

    games = parse_epl_season(season)
    frame = finalize_games(games)
    out_path = write_games("epl", season, frame, out_dir)
    print(
        f"Wrote {out_path} ({len(frame)} games, {out_path.stat().st_size:,} bytes)",
        flush=True,
    )
    return out_path


def count_requests(leagues: list[str], seasons: list[int]) -> int:
    total = 0
    if "nhl" in leagues:
        total += len(seasons)
    if "nba" in leagues:
        # monthly schedule pages (Oct-Jun) + playoffs summary page per season
        total += len(seasons) * (len(NBA_SCHEDULE_MONTHS) + 1)
    if "epl" in leagues:
        total += len(seasons)
    return total


def download_all(
    seasons: list[int],
    leagues: list[str],
    out_dir: Path,
    *,
    skip_existing: bool,
) -> list[Path]:
    html_cache: dict[str, str] = {}
    written: list[Path] = []

    jobs: list[tuple[str, int]] = []
    for league in order_leagues(leagues):
        for season in seasons:
            jobs.append((league, season))

    progress = Progress(len(jobs))
    for league, season in jobs:
        progress.step(f"{league.upper()} {season}")
        if league == "nhl":
            path = download_nhl_season(season, html_cache, out_dir, skip_existing=skip_existing)
        elif league == "nba":
            path = download_nba_season(season, html_cache, out_dir, skip_existing=skip_existing)
        elif league == "epl":
            path = download_epl_season(season, out_dir, skip_existing=skip_existing)
        else:
            raise ValueError(f"Unknown league: {league}")
        if path is not None:
            written.append(path)

    return written


def parse_args() -> argparse.Namespace:
    global REQUEST_DELAY_SEC
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--seasons",
        nargs="*",
        type=int,
        default=DEFAULT_SEASONS,
        help="End-year seasons to download (default: 2010-2025)",
    )
    parser.add_argument(
        "--leagues",
        nargs="*",
        choices=["nba", "nhl", "epl"],
        default=["nhl", "epl", "nba"],
        help="Leagues to download (default: all three)",
    )
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=ROOT,
        help="Output directory root",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Re-download even when the CSV already exists",
    )
    parser.add_argument(
        "--delay",
        type=int,
        default=DEFAULT_REQUEST_DELAY_SEC,
        help=f"Seconds to wait after each HTTP request (minimum: {DEFAULT_REQUEST_DELAY_SEC})",
    )
    args = parser.parse_args()
    REQUEST_DELAY_SEC = max(DEFAULT_REQUEST_DELAY_SEC, args.delay)
    return args


def main() -> None:
    args = parse_args()
    seasons = sorted(set(args.seasons))
    leagues = order_leagues(list(args.leagues))
    out_dir = args.out_dir.resolve()

    approx_requests = count_requests(leagues, seasons)
    print(
        f"Starting game download for leagues={leagues}, seasons={seasons[0]}-{seasons[-1]}",
        flush=True,
    )
    print(
        f"Output root: {out_dir} | request delay: {REQUEST_DELAY_SEC}s | "
        f"approx minimum runtime: {format_duration(approx_requests * REQUEST_DELAY_SEC)}",
        flush=True,
    )
    if "epl" in leagues:
        print(
            "EPL note: fbref.com is Cloudflare-protected; using football-data.co.uk CSVs "
            "with team-name normalization instead.",
            flush=True,
        )

    try:
        written = download_all(
            seasons,
            leagues,
            out_dir,
            skip_existing=not args.force,
        )
    except urllib.error.HTTPError as exc:
        raise SystemExit(f"HTTP error {exc.code} for {exc.url}") from exc
    except urllib.error.URLError as exc:
        raise SystemExit(f"Network error: {exc.reason}") from exc

    print(f"Done. Wrote {len(written)} file(s).", flush=True)


if __name__ == "__main__":
    main()
