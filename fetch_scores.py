import argparse
import time
from datetime import datetime
from pathlib import Path

import requests
from openpyxl import Workbook, load_workbook

ESPN_SCOREBOARD_URL = (
    "https://site.api.espn.com/apis/site/v2/sports/football/college-football/scoreboard"
)
EXCEL_FILE = Path("fbs_games.xlsx")
SHEET_NAME = "Games"

HEADERS = [
    "Game_ID",
    "Season_Type",
    "Week",
    "Date",
    "Team",
    "Team_ID",
    "Opponent",
    "Opponent_ID",
    "Location",
    "Points_For",
    "Points_Against",
]


def fetch_scoreboard(params: dict | None = None) -> dict:
    """Fetch FBS scoreboard data from ESPN."""
    query = {"groups": 80, "limit": 500}
    if params:
        query.update(params)
    resp = requests.get(ESPN_SCOREBOARD_URL, params=query, timeout=30)
    resp.raise_for_status()
    return resp.json()


def parse_completed_games(data: dict) -> dict[str, list[list]]:
    """Return a dict mapping Game_ID -> [home_row, away_row] for completed games."""
    games: dict[str, list[list]] = {}
    default_season_type = data.get("season", {}).get("type", "")
    default_week = data.get("week", {}).get("number", "")

    for event in data.get("events", []):
        game_id = str(event.get("id", ""))
        if not game_id:
            continue

        status = event.get("status", {}).get("type", {})
        if not status.get("completed", False):
            continue

        competitions = event.get("competitions", [])
        if not competitions:
            continue

        comp = competitions[0]
        competitors = comp.get("competitors", [])
        if len(competitors) != 2:
            continue

        home = next((c for c in competitors if c.get("homeAway") == "home"), None)
        away = next((c for c in competitors if c.get("homeAway") == "away"), None)
        if not home or not away:
            continue

        try:
            home_score = int(home["score"])
            away_score = int(away["score"])
        except (KeyError, TypeError, ValueError):
            continue

        is_neutral = comp.get("neutralSite", False)
        home_loc = "Neutral" if is_neutral else "Home"
        away_loc = "Neutral" if is_neutral else "Away"

        date_str = event.get("date", "")[:10]
        season_type = event.get("season", {}).get("type", default_season_type)
        week_num = event.get("week", {}).get("number", default_week)

        home_name = home["team"]["displayName"]
        home_id = str(home["team"]["id"])
        away_name = away["team"]["displayName"]
        away_id = str(away["team"]["id"])

        games[game_id] = [
            [
                game_id,
                season_type,
                week_num,
                date_str,
                home_name,
                home_id,
                away_name,
                away_id,
                home_loc,
                home_score,
                away_score,
            ],
            [
                game_id,
                season_type,
                week_num,
                date_str,
                away_name,
                away_id,
                home_name,
                home_id,
                away_loc,
                away_score,
                home_score,
            ],
        ]

    return games


def load_existing_games() -> dict[str, list[list]]:
    """Read existing rows from fbs_games.xlsx grouped by Game_ID."""
    existing: dict[str, list[list]] = {}
    if not EXCEL_FILE.exists():
        return existing

    wb = load_workbook(EXCEL_FILE)
    if SHEET_NAME not in wb.sheetnames:
        return existing

    ws = wb[SHEET_NAME]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None:
            game_id = str(row[0])
            existing.setdefault(game_id, []).append(list(row))

    return existing


def write_workbook(games: dict[str, list[list]]) -> None:
    """Create a fresh workbook and overwrite fbs_games.xlsx."""
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append(HEADERS)

    # Sort games chronologically: (Season_Type, Week, Date, Game_ID)
    sorted_game_ids = sorted(
        games.keys(),
        key=lambda gid: (
            int(games[gid][0][1] or 0),
            int(games[gid][0][2] or 0),
            str(games[gid][0][3] or ""),
            gid,
        ),
    )

    for gid in sorted_game_ids:
        for row in games[gid]:
            ws.append(row)

    # Overwrites EXCEL_FILE if it already exists
    wb.save(EXCEL_FILE)


def fetch_season_games(season: int) -> dict[str, list[list]]:
    """Fetch all completed regular-season (Weeks 1-16) and postseason games."""
    all_games: dict[str, list[list]] = {}

    for week in range(1, 17):
        print(f"Fetching {season} Regular Season Week {week}...")
        data = fetch_scoreboard({"dates": season, "seasontype": 2, "week": week})
        week_games = parse_completed_games(data)
        all_games.update(week_games)
        time.sleep(0.25)

    print(f"Fetching {season} Postseason...")
    post_data = fetch_scoreboard({"dates": season, "seasontype": 3, "week": 1})
    all_games.update(parse_completed_games(post_data))

    return all_games


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Update fbs_games.xlsx with completed FBS college football scores."
    )
    parser.add_argument(
        "--backfill",
        action="store_true",
        help="Rebuild fbs_games.xlsx from scratch for the full season and overwrite it.",
    )
    parser.add_argument(
        "--season",
        type=int,
        default=None,
        help="Season year to backfill (auto-detected from ESPN if omitted).",
    )
    args = parser.parse_args()

    if args.backfill:
        season = args.season
        if season is None:
            current_data = fetch_scoreboard()
            season = current_data.get("season", {}).get("year", datetime.now().year)

        games = fetch_season_games(season)
        write_workbook(games)
        print(f"Backfill complete: overwrote {EXCEL_FILE} with {len(games)} games ({len(games) * 2} rows).")
    else:
        existing_games = load_existing_games()
        current_data = fetch_scoreboard()
        new_games = parse_completed_games(current_data)

        before_count = len(existing_games)
        existing_games.update(new_games)
        added_count = len(existing_games) - before_count

        write_workbook(existing_games)
        print(
            f"Weekly update complete: added {added_count} new games "
            f"({len(existing_games)} total games saved to {EXCEL_FILE})."
        )


if __name__ == "__main__":
    main()
