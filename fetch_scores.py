import argparse
import csv
import time
from datetime import date
from pathlib import Path
import requests

SCOREBOARD_URL = (
    "https://site.api.espn.com/apis/site/v2/sports/football/college-football/scoreboard"
)
CSV_FILE = Path("scores.csv")
FIELDNAMES = [
    "game_id",
    "date",
    "week",
    "home_team",
    "home_score",
    "away_team",
    "away_score",
    "status",
]


def fetch_scoreboard(extra_params=None):
    params = {"groups": 80, "limit": 200}
    if extra_params:
        params.update(extra_params)
    resp = requests.get(SCOREBOARD_URL, params=params, timeout=30)
    resp.raise_for_status()
    return resp.json()


def resolve_season_year():
    data = fetch_scoreboard({"limit": 1})
    return int(data.get("season", {}).get("year", date.today().year))


def fetch_season_events(season):
    events = []

    # Regular season: Weeks 1–15 (covers Week 0/1 through Conference Championships & Army-Navy)
    for week in range(1, 16):
        data = fetch_scoreboard({"dates": season, "seasontype": 2, "week": week})
        events.extend(data.get("events", []))
        time.sleep(0.25)

    # Postseason: Bowl games & CFP
    post_data = fetch_scoreboard({"dates": season, "seasontype": 3, "week": 1})
    events.extend(post_data.get("events", []))

    return events


def parse_game(event):
    if not event.get("status", {}).get("type", {}).get("completed", False):
        return None

    comp = event["competitions"][0]
    competitors = {c["homeAway"]: c for c in comp["competitors"]}
    home = competitors["home"]
    away = competitors["away"]

    return {
        "game_id": event["id"],
        "date": event["date"][:10],
        "week": event.get("week", {}).get("number", ""),
        "home_team": home["team"]["displayName"],
        "home_score": home.get("score", ""),
        "away_team": away["team"]["displayName"],
        "away_score": away.get("score", ""),
        "status": event["status"]["type"]["description"],
    }


def load_existing():
    if not CSV_FILE.exists():
        return {}
    with CSV_FILE.open(newline="", encoding="utf-8") as f:
        return {row["game_id"]: row for row in csv.DictReader(f)}


def save_scores(rows_by_id):
    sorted_rows = sorted(rows_by_id.values(), key=lambda r: (r["date"], r["game_id"]))
    with CSV_FILE.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
        writer.writeheader()
        writer.writerows(sorted_rows)


def parse_args():
    parser = argparse.ArgumentParser(description="Fetch completed FBS football scores.")
    parser.add_argument(
        "--backfill",
        action="store_true",
        help="Fetch all completed regular-season and postseason games for a season.",
    )
    parser.add_argument(
        "--season",
        type=int,
        default=None,
        help="Season year to backfill (defaults to the active ESPN season).",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    existing = load_existing()

    if args.backfill:
        season = args.season or resolve_season_year()
        print(f"Backfilling season {season}...")
        events = fetch_season_events(season)
    else:
        events = fetch_scoreboard().get("events", [])

    updated = 0
    for event in events:
        row = parse_game(event)
        if row:
            existing[row["game_id"]] = row
            updated += 1

    save_scores(existing)
    print(f"Processed {updated} completed games ({len(existing)} total in {CSV_FILE}).")


if __name__ == "__main__":
    main()