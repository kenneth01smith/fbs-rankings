# -*- coding: utf-8 -*-
"""
Created on Fri Dec  4 20:40:39 2026

@author: ksmith706
"""

import argparse
from pathlib import Path
import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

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
API_URL = "https://site.api.espn.com/apis/site/v2/sports/football/college-football/scoreboard"


def load_or_create_workbook():
    if EXCEL_FILE.exists():
        wb = load_workbook(EXCEL_FILE)
        if SHEET_NAME in wb.sheetnames:
            return wb, wb[SHEET_NAME]
        ws = wb.create_sheet(SHEET_NAME)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME

    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    return wb, ws


def get_existing_game_ids(ws):
    return {
        str(row[0])
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True)
        if row[0] is not None
    }


def fetch_games(week=None, seasontype=None, year=None):
    params = {"groups": 80, "limit": 200}
    if week is not None:
        params["week"] = week
    if seasontype is not None:
        params["seasontype"] = seasontype
    if year is not None:
        params["dates"] = year

    response = requests.get(API_URL, params=params, timeout=15)
    response.raise_for_status()
    return response.json()


def main():
    parser = argparse.ArgumentParser(description="Fetch completed FBS scores from ESPN.")
    parser.add_argument("--week", type=int, help="Optional week number")
    parser.add_argument("--seasontype", type=int, help="2 = Regular Season, 3 = Postseason")
    parser.add_argument("--year", type=int, help="Optional season year (e.g., 2026)")
    args = parser.parse_args()

    file_existed = EXCEL_FILE.exists()
    wb, ws = load_or_create_workbook()
    existing_ids = get_existing_game_ids(ws)

    data = fetch_games(week=args.week, seasontype=args.seasontype, year=args.year)
    season_type = data.get("season", {}).get("type")
    week_num = data.get("week", {}).get("number")

    new_rows = []
    for event in data.get("events", []):
        game_id = str(event["id"])
        comp = event["competitions"][0]

        if not comp["status"]["type"].get("completed") or game_id in existing_ids:
            continue

        is_neutral = comp.get("neutralSite", False)
        competitors = comp["competitors"]
        home = next(c for c in competitors if c["homeAway"] == "home")
        away = next(c for c in competitors if c["homeAway"] == "away")
        game_date = event["date"][:10]

        home_score = int(home["score"])
        away_score = int(away["score"])

        new_rows.append([
            game_id, season_type, week_num, game_date,
            home["team"]["displayName"], str(home["team"]["id"]),
            away["team"]["displayName"], str(away["team"]["id"]),
            "Neutral" if is_neutral else "Home",
            home_score, away_score,
        ])
        new_rows.append([
            game_id, season_type, week_num, game_date,
            away["team"]["displayName"], str(away["team"]["id"]),
            home["team"]["displayName"], str(home["team"]["id"]),
            "Neutral" if is_neutral else "Away",
            away_score, home_score,
        ])

    for row in new_rows:
        ws.append(row)

    if new_rows or not file_existed:
        wb.save(EXCEL_FILE)
        print(f"Added {len(new_rows) // 2} completed games to {EXCEL_FILE}.")
    else:
        print("No new completed games found.")


if __name__ == "__main__":
    main()