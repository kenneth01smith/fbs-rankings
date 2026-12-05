import datetime
import requests
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

EXCEL_FILE = "fbs_games.xlsx"
SEASON = datetime.date.today().year

# Placeholder initial ratings by tier
TIER_CONFIG = [
    ("P4+", "Power 4 conferences (ACC, Big Ten, Big 12, SEC) + Notre Dame", 1500),
    ("G6", "All other FBS teams (incl. Pac-12 and other FBS Independents)", 1200),
    ("FCS", "Division I FCS teams", 500),
    ("Other", "Non-D1 teams appearing in Games data", 0),
]
TIER_RATINGS = {tier: rating for tier, _, rating in TIER_CONFIG}

# ESPN conference IDs & name fallbacks for Power 4
P4_CONFERENCE_IDS = {"1", "4", "5", "8"}  # ACC=1, Big 12=4, Big Ten=5, SEC=8
P4_CONFERENCE_NAMES = {
    "acc",
    "atlantic coast conference",
    "big ten",
    "big ten conference",
    "big 12",
    "big 12 conference",
    "sec",
    "southeastern conference",
}
P4_PLUS_TEAM_IDS = {"87"}  # Notre Dame Fighting Irish

ESPN_TEAMS_BY_CONF_URL = (
    "https://site.web.api.espn.com/apis/site/v2/sports/football/"
    "college-football/teams"
)
ESPN_STANDINGS_URL = (
    "https://site.api.espn.com/apis/v2/sports/football/"
    "college-football/standings"
)


def normalize_id(val) -> str:
    """Ensure Team_IDs are clean strings ('87', not 87 or '87.0')."""
    if pd.isna(val):
        return ""
    s = str(val).strip()
    try:
        return str(int(float(s)))
    except ValueError:
        return s


def _extract_group_teams(
    group_node: dict,
    division_label: str,
    out: dict,
    parent_conf: str = "",
    parent_conf_id: str = "",
):
    """Recursively collect teams from an ESPN conference/division group node."""
    conf_name = group_node.get("shortName") or group_node.get("name") or parent_conf
    conf_id = str(group_node.get("id", "") or parent_conf_id)

    for team_entry in group_node.get("teams", []):
        team = team_entry.get("team", team_entry)
        tid = normalize_id(team.get("id"))
        if not tid or tid in out:
            continue
        out[tid] = {
            "Team_ID": tid,
            "Team": team.get("displayName") or team.get("name") or "",
            "Division": division_label,
            "Conference": conf_name,
            "Conference_ID": conf_id,
        }

    for child in group_node.get("children", []):
        _extract_group_teams(child, division_label, out, conf_name, conf_id)


def fetch_division_teams(group_id: int, division_label: str) -> dict:
    """
    Fetch all teams + conference assignments for an ESPN CFB division:
      80 = FBS, 81 = FCS.
    Uses ESPN's conference-grouped teams endpoint with a standings fallback.
    """
    teams = {}

    try:
        resp = requests.get(
            ESPN_TEAMS_BY_CONF_URL,
            params={
                "groups": group_id,
                "groupType": "conference",
                "enable": "groups",
                "limit": 500,
            },
            timeout=20,
        )
        resp.raise_for_status()
        data = resp.json()
        leagues = data.get("sports", [{}])[0].get("leagues", [{}])
        groups = leagues[0].get("groups", []) if leagues else []
        for grp in groups:
            _extract_group_teams(grp, division_label, teams)
    except Exception as exc:
        print(f"Primary teams endpoint warning for group {group_id}: {exc}")

    if teams:
        return teams

    resp = requests.get(
        ESPN_STANDINGS_URL,
        params={"group": group_id, "season": SEASON},
        timeout=20,
    )
    resp.raise_for_status()
    data = resp.json()
    for conf in data.get("children", []):
        conf_name = conf.get("shortName") or conf.get("name") or ""
        conf_id = str(conf.get("id", ""))
        for entry in conf.get("standings", {}).get("entries", []):
            team = entry.get("team", {})
            tid = normalize_id(team.get("id"))
            if not tid or tid in teams:
                continue
            teams[tid] = {
                "Team_ID": tid,
                "Team": team.get("displayName") or team.get("name") or "",
                "Division": division_label,
                "Conference": conf_name,
                "Conference_ID": conf_id,
            }

    return teams


def classify_tier(team_row: dict) -> str:
    """Assign P4+, G6, FCS, or Other."""
    division = team_row["Division"]
    if division == "FBS":
        conf_id = str(team_row.get("Conference_ID", ""))
        conf_name = str(team_row.get("Conference", "")).strip().lower()
        team_name = str(team_row.get("Team", "")).strip().lower()
        if (
            team_row["Team_ID"] in P4_PLUS_TEAM_IDS
            or "notre dame" in team_name
            or conf_id in P4_CONFERENCE_IDS
            or conf_name in P4_CONFERENCE_NAMES
        ):
            return "P4+"
        return "G6"
    if division == "FCS":
        return "FCS"
    return "Other"


def build_week_columns(games_df: pd.DataFrame) -> list:
    """Return ordered list of week column labels derived from Games."""
    if games_df.empty:
        return []
    pairs = (
        games_df[["Season_Type", "Week"]]
        .drop_duplicates()
        .sort_values(["Season_Type", "Week"])
        .itertuples(index=False)
    )
    cols = []
    post_weeks = sorted(
        games_df.loc[games_df["Season_Type"] == 3, "Week"].dropna().unique()
    )
    for stype, wk in pairs:
        wk_int = int(wk)
        if int(stype) == 2:
            cols.append(f"Week_{wk_int}")
        elif int(stype) == 3:
            cols.append("Postseason" if len(post_weeks) == 1 else f"Postseason_{wk_int}")
        else:
            cols.append(f"Type{int(stype)}_W{wk_int}")
    return cols


def style_workbook(writer: pd.ExcelWriter):
    """Apply clean header styling, freeze panes, auto-filters, and column widths."""
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for ws in writer.book.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 42)


def main():
    # 1. Load existing Games tab
    games_df = pd.read_excel(EXCEL_FILE, sheet_name="Games")
    games_df["Team_ID"] = games_df["Team_ID"].apply(normalize_id)
    games_df["Opponent_ID"] = games_df["Opponent_ID"].apply(normalize_id)

    # 2. Fetch ESPN FBS (80) and FCS (81) directories
    print("Fetching FBS (group 80) and FCS (group 81) team directories from ESPN...")
    fbs_teams = fetch_division_teams(80, "FBS")
    fcs_teams = fetch_division_teams(81, "FCS")

    # Combine: FBS takes precedence if a transitioning team appears in both
    all_teams = dict(fbs_teams)
    for tid, info in fcs_teams.items():
        if tid not in all_teams:
            all_teams[tid] = info

    # 3. Add any Non-D1 ('Other') teams that appear in Games
    game_team_lookup = {}
    for _, row in games_df.iterrows():
        if row["Team_ID"]:
            game_team_lookup.setdefault(row["Team_ID"], row["Team"])
        if row["Opponent_ID"]:
            game_team_lookup.setdefault(row["Opponent_ID"], row["Opponent"])

    for tid, tname in game_team_lookup.items():
        if tid not in all_teams:
            all_teams[tid] = {
                "Team_ID": tid,
                "Team": tname,
                "Division": "Non-D1",
                "Conference": "Non-D1 / Other",
                "Conference_ID": "",
            }

    # 4. Tally Games_Played, Wins, Losses from Games tab
    stats = (
        games_df.assign(
            Win=(games_df["Points_For"] > games_df["Points_Against"]).astype(int),
            Loss=(games_df["Points_For"] < games_df["Points_Against"]).astype(int),
        )
        .groupby("Team_ID", as_index=False)
        .agg(Games_Played=("Game_ID", "count"), Wins=("Win", "sum"), Losses=("Loss", "sum"))
    )

    # 5. Build Teams DataFrame
    team_records = []
    for info in all_teams.values():
        tier = classify_tier(info)
        team_records.append(
            {
                "Team_ID": info["Team_ID"],
                "Team": info["Team"],
                "Division": info["Division"],
                "Conference": info["Conference"],
                "Tier": tier,
                "Initial_Rating": TIER_RATINGS[tier],
            }
        )

    teams_df = pd.DataFrame(team_records).merge(stats, on="Team_ID", how="left")
    for col in ["Games_Played", "Wins", "Losses"]:
        teams_df[col] = teams_df[col].fillna(0).astype(int)

    tier_order = {"P4+": 0, "G6": 1, "FCS": 2, "Other": 3}
    teams_df["_tier_sort"] = teams_df["Tier"].map(tier_order)
    teams_df = (
        teams_df.sort_values(["_tier_sort", "Conference", "Team"])
        .drop(columns=["_tier_sort"])
        .reset_index(drop=True)
    )

    # 6. Build Tier_Config DataFrame
    tier_config_df = pd.DataFrame(
        TIER_CONFIG, columns=["Tier", "Description", "Initial_Rating"]
    )

    # 7. Build Weekly_Ratings DataFrame (placeholder initial ratings for every week)
    week_cols = build_week_columns(games_df)
    weekly_df = teams_df[["Team_ID", "Team", "Conference", "Tier"]].copy()
    weekly_df["Preseason"] = teams_df["Initial_Rating"]
    for col in week_cols:
        weekly_df[col] = teams_df["Initial_Rating"]
    weekly_df["Current_Rating"] = teams_df["Initial_Rating"]

    # 8. Build FBS_Rankings DataFrame (FBS teams only, sorted by Current_Rating)
    fbs_rankings_df = (
        teams_df.loc[
            teams_df["Division"] == "FBS",
            ["Team_ID", "Team", "Conference", "Tier", "Wins", "Losses", "Initial_Rating"],
        ]
        .merge(weekly_df[["Team_ID", "Current_Rating"]], on="Team_ID", how="left")
        .copy()
    )
    fbs_rankings_df["Record"] = (
        fbs_rankings_df["Wins"].astype(str) + "-" + fbs_rankings_df["Losses"].astype(str)
    )
    fbs_rankings_df["Rating_Change"] = (
        fbs_rankings_df["Current_Rating"] - fbs_rankings_df["Initial_Rating"]
    )
    fbs_rankings_df = fbs_rankings_df.sort_values(
        by=["Current_Rating", "Wins", "Losses", "Team"],
        ascending=[False, False, True, True],
    ).reset_index(drop=True)

    fbs_rankings_df.insert(
        0,
        "Rank",
        fbs_rankings_df["Current_Rating"].rank(ascending=False, method="min").astype(int),
    )
    fbs_rankings_df = fbs_rankings_df[
        [
            "Rank",
            "Team_ID",
            "Team",
            "Conference",
            "Tier",
            "Record",
            "Wins",
            "Losses",
            "Initial_Rating",
            "Current_Rating",
            "Rating_Change",
        ]
    ]

    # 9. Save all 5 tabs back to fbs_games.xlsx
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        games_df.to_excel(writer, sheet_name="Games", index=False)
        fbs_rankings_df.to_excel(writer, sheet_name="FBS_Rankings", index=False)
        weekly_df.to_excel(writer, sheet_name="Weekly_Ratings", index=False)
        teams_df.to_excel(writer, sheet_name="Teams", index=False)
        tier_config_df.to_excel(writer, sheet_name="Tier_Config", index=False)
        style_workbook(writer)

    print(f"\nWorkbook updated successfully: {EXCEL_FILE}")
    print(f"FBS_Rankings rows: {len(fbs_rankings_df)}")
    print("\nTeam counts by tier:")
    print(
        teams_df["Tier"]
        .value_counts()
        .reindex(["P4+", "G6", "FCS", "Other"], fill_value=0)
        .to_string()
    )


if __name__ == "__main__":
    main()