import datetime
import math
import numpy as np
import pandas as pd
import requests
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

EXCEL_FILE = "fbs_games.xlsx"
SEASON = datetime.date.today().year

# --- Model Parameters (easy to tune later) ---
K_PRIOR = 175.0          # Controls freedom to move away from tier Initial_Rating
HFA_BASE = 40.0          # HFA when a team's home and non-home records are equal
HFA_SCALE = 80.0         # Elo points added per +1.00 smoothed home vs. non-home win-rate gap
HFA_PRIOR_GAMES = 3.0    # Shrinkage weight (higher = more conservative in small samples)
HFA_MIN = 0.0            # Floor so a home game isn't treated as a disadvantage
HFA_MAX = 110.0          # Cap on maximum team-specific HFA
HFA_MOV_WEIGHT = 0.5     # Blend weight: 0.0 = record only, 0.5 = 50/50 record & MOV, 1.0 = MOV only
MOV_NORM_MARGIN = 14.0   # Margin where MOV weight equals 1.0: ln(MOV+1) / ln(14+1)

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

ELO_BETA = math.log(10.0) / 400.0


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


def build_week_specs(games_df: pd.DataFrame) -> list:
    """Return ordered list of (season_type, week_num, col_name) from Games."""
    if games_df.empty:
        return []
    pairs = (
        games_df[["Season_Type", "Week"]]
        .dropna()
        .drop_duplicates()
        .sort_values(["Season_Type", "Week"])
        .itertuples(index=False)
    )
    post_weeks = sorted(
        games_df.loc[games_df["Season_Type"] == 3, "Week"].dropna().unique()
    )
    specs = []
    for stype, wk in pairs:
        st_int = int(stype)
        wk_int = int(wk)
        if st_int == 2:
            col_name = f"Week_{wk_int}"
        elif st_int == 3:
            col_name = "Postseason" if len(post_weeks) == 1 else f"Postseason_{wk_int}"
        else:
            col_name = f"Type{st_int}_W{wk_int}"
        specs.append((st_int, wk_int, col_name))
    return specs

def compute_team_hfa(
    team_ids: list,
    unique_games: pd.DataFrame,
    hfa_base: float = HFA_BASE,
    hfa_scale: float = HFA_SCALE,
    prior_games: float = HFA_PRIOR_GAMES,
    hfa_min: float = HFA_MIN,
    hfa_max: float = HFA_MAX,
    mov_norm: float = MOV_NORM_MARGIN,
    mov_weight: float = HFA_MOV_WEIGHT,
) -> np.ndarray:
    """Calculate team-specific HFA from home vs. non-home win rate and log-MOV splits."""
    n = len(team_ids)
    id_to_idx = {tid: idx for idx, tid in enumerate(team_ids)}
    log_denom = math.log(mov_norm + 1.0)

    home_wins = np.zeros(n, dtype=float)
    home_mov = np.zeros(n, dtype=float)
    home_games = np.zeros(n, dtype=float)
    non_home_wins = np.zeros(n, dtype=float)
    non_home_mov = np.zeros(n, dtype=float)
    non_home_games = np.zeros(n, dtype=float)

    for row in unique_games.itertuples(index=False):
        i = id_to_idx.get(row.Team_ID)
        j = id_to_idx.get(row.Opponent_ID)
        if i is None or j is None or i == j:
            continue

        pf = float(row.Points_For)
        pa = float(row.Points_Against)
        s_i = 1.0 if pf > pa else (0.0 if pf < pa else 0.5)
        s_j = 1.0 - s_i

        margin = pf - pa
        signed_mov = (
            math.copysign(math.log(abs(margin) + 1.0) / log_denom, margin)
            if margin != 0.0
            else 0.0
        )

        loc = str(getattr(row, "Location", "")).strip().lower()
        if loc in ("home", "h"):
            home_games[i] += 1.0
            home_wins[i] += s_i
            home_mov[i] += signed_mov
            non_home_games[j] += 1.0
            non_home_wins[j] += s_j
            non_home_mov[j] -= signed_mov
        elif loc in ("away", "a"):
            non_home_games[i] += 1.0
            non_home_wins[i] += s_i
            non_home_mov[i] += signed_mov
            home_games[j] += 1.0
            home_wins[j] += s_j
            home_mov[j] -= signed_mov
        else:
            non_home_games[i] += 1.0
            non_home_wins[i] += s_i
            non_home_mov[i] += signed_mov
            non_home_games[j] += 1.0
            non_home_wins[j] += s_j
            non_home_mov[j] -= signed_mov

    team_hfa = np.full(n, hfa_base, dtype=float)
    has_both = (home_games > 0) & (non_home_games > 0)
    if np.any(has_both):
        n_h = home_games[has_both]
        n_nh = non_home_games[has_both]

        win_diff = (home_wins[has_both] / n_h) - (non_home_wins[has_both] / n_nh)
        mov_diff = ((home_mov[has_both] / n_h) - (non_home_mov[has_both] / n_nh)) / 2.0
        combined_diff = (1.0 - mov_weight) * win_diff + mov_weight * mov_diff

        eff_n = (2.0 * n_h * n_nh) / (n_h + n_nh)
        shrink = eff_n / (eff_n + prior_games)
        team_hfa[has_both] = np.clip(
            hfa_base + hfa_scale * combined_diff * shrink, hfa_min, hfa_max
        )

    return team_hfa

def solve_static_elo(
    team_ids: list,
    initial_ratings: np.ndarray,
    games_subset: pd.DataFrame,
    k_prior: float = K_PRIOR,
    mov_norm: float = MOV_NORM_MARGIN,
    tol: float = 1e-6,
    max_iter: int = 50,
) -> np.ndarray:
    """
    Solve Whole-Season Static Elo via MAP Bradley-Terry estimation with
    Option 1 logarithmic MOV weights:
      R_i = R_{i,0} + k_prior * sum_g w_g * (S_g - E_ij)
      w_g = ln(|MOV| + 1) / ln(mov_norm + 1)
    Order-invariant: every game in games_subset receives identical calendar weight.
    """
    n = len(team_ids)
    r0 = initial_ratings.astype(float).copy()
    if games_subset.empty:
        return r0

    id_to_idx = {tid: idx for idx, tid in enumerate(team_ids)}
    valid = games_subset.dropna(subset=["Points_For", "Points_Against"])
    if "Game_ID" in valid.columns:
        unique_games = valid.drop_duplicates(subset=["Game_ID"])
    else:
        unique_games = valid
    team_hfa = compute_team_hfa(team_ids, unique_games, mov_norm=mov_norm)

    i_list, j_list, h_list, s_list, w_list = [], [], [], [], []
    log_denom = math.log(mov_norm + 1.0)

    for row in unique_games.itertuples(index=False):
        i = id_to_idx.get(row.Team_ID)
        j = id_to_idx.get(row.Opponent_ID)
        if i is None or j is None or i == j:
            continue

        pf = float(row.Points_For)
        pa = float(row.Points_Against)
        mov = abs(pf - pa)
        w = math.log(mov + 1.0) / log_denom
        if w == 0.0:
            continue

        s = 1.0 if pf > pa else (0.0 if pf < pa else 0.5)
        loc = str(getattr(row, "Location", "")).strip().lower()
        if loc in ("home", "h"):
            h = team_hfa[i]
        elif loc in ("away", "a"):
            h = -team_hfa[j]
        else:
            h = 0.0

        i_list.append(i)
        j_list.append(j)
        h_list.append(h)
        s_list.append(s)
        w_list.append(w)

    if not i_list:
        return r0

    idx_i = np.array(i_list, dtype=int)
    idx_j = np.array(j_list, dtype=int)
    h_arr = np.array(h_list, dtype=float)
    s_arr = np.array(s_list, dtype=float)
    w_arr = np.array(w_list, dtype=float)

    def objective(r: np.ndarray) -> float:
        prior_term = -0.5 / k_prior * np.sum((r - r0) ** 2)
        z = ELO_BETA * (r[idx_i] + h_arr - r[idx_j])
        ll_term = np.sum(w_arr * (s_arr * z - np.logaddexp(0.0, z))) / ELO_BETA
        return float(prior_term + ll_term)

    r = r0.copy()
    obj = objective(r)

    for _ in range(max_iter):
        z = np.clip(ELO_BETA * (r[idx_i] + h_arr - r[idx_j]), -500.0, 500.0)
        p = 1.0 / (1.0 + np.exp(-z))

        grad = (r0 - r) / k_prior
        diff = w_arr * (s_arr - p)
        np.add.at(grad, idx_i, diff)
        np.add.at(grad, idx_j, -diff)

        if np.max(np.abs(grad)) < tol:
            break

        hess_w = ELO_BETA * w_arr * p * (1.0 - p)
        neg_H = np.diag(np.full(n, 1.0 / k_prior, dtype=float))
        np.add.at(neg_H, (idx_i, idx_i), hess_w)
        np.add.at(neg_H, (idx_j, idx_j), hess_w)
        np.add.at(neg_H, (idx_i, idx_j), -hess_w)
        np.add.at(neg_H, (idx_j, idx_i), -hess_w)

        step = np.linalg.solve(neg_H, grad)

        alpha = 1.0
        while alpha > 1e-6:
            r_new = r + alpha * step
            obj_new = objective(r_new)
            if obj_new >= obj - 1e-12:
                r = r_new
                obj = obj_new
                break
            alpha *= 0.5

        if np.max(np.abs(alpha * step)) < tol:
            break

    return r


def style_workbook(writer: pd.ExcelWriter):
    """Apply clean header styling, number formatting, freeze panes, and widths."""
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    rating_sheet_names = {"FBS_Rankings", "Weekly_Ratings"}
    non_rating_cols = {
        "Rank",
        "Team_ID",
        "Team",
        "Conference",
        "Tier",
        "Record",
        "Wins",
        "Losses",
    }

    for ws in writer.book.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        if ws.title in rating_sheet_names:
            for col in ws.iter_cols(min_row=2):
                header_val = ws.cell(row=1, column=col[0].column).value
                if header_val not in non_rating_cols:
                    for cell in col:
                        if isinstance(cell.value, (int, float)):
                            cell.number_format = "0.00"

        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 42)
        
        INT_COLS = {"Rank", "Prev_Rank", "Peak", "Low"}
        SIGNED_INT_COLS = {"Rank_Change", "Season_Change"}
        SIGNED_FLOAT_COLS = {"Rating_Change"}
    
        SIGNED_INT_FMT = '[Color10]+0;[Red]-0;"-"'
        SIGNED_FLOAT_FMT = '[Color10]+0.00;[Red]-0.00;"0.00"'  # Change "0.00" to "-" if you prefer dashes
    
        is_weekly_rankings = ws.title == "Weekly_Rankings"

    for col_idx, header_cell in enumerate(ws[1], start=1):
        header = str(header_cell.value or "").strip()

        if header in SIGNED_INT_COLS:
            num_fmt = SIGNED_INT_FMT
        elif header in SIGNED_FLOAT_COLS:
            num_fmt = SIGNED_FLOAT_FMT
        elif header in INT_COLS or (
            is_weekly_rankings and header not in ("Team_ID", "Team", "Conference")
        ):
            num_fmt = "0"
        else:
            continue

        for row_idx in range(2, ws.max_row + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            if c.value is not None:
                c.number_format = num_fmt
                c.alignment = Alignment(horizontal="center")

def build_weekly_rankings(
    teams_df: pd.DataFrame,
    weekly_df: pd.DataFrame,
    fbs_team_ids,
    week_cols: list,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Build FBS-only Weekly_Rankings and latest week-over-week movement deltas."""
    id_cols = [c for c in ["Team_ID", "Team", "Conference"] if c in teams_df.columns]
    fbs_meta = teams_df[teams_df["Team_ID"].isin(fbs_team_ids)][id_cols].copy()

    if not week_cols:
        empty_movers = pd.DataFrame(
            columns=["Team_ID", "Rank", "Prev_Rank", "Rank_Change", "Rating_Change"]
        )
        return fbs_meta.reset_index(drop=True), empty_movers

    fbs_ratings = fbs_meta.merge(
        weekly_df[["Team_ID"] + week_cols], on="Team_ID", how="left"
    )

    weekly_rankings = fbs_meta.copy()
    for col in week_cols:
        weekly_rankings[col] = (
            fbs_ratings[col].rank(ascending=False, method="min").astype("Int64")
        )

    # Season-long trajectory summary columns
    weekly_rankings["Peak"] = weekly_rankings[week_cols].min(axis=1).astype("Int64")
    weekly_rankings["Low"] = weekly_rankings[week_cols].max(axis=1).astype("Int64")
    if len(week_cols) >= 2:
        weekly_rankings["Season_Change"] = (
            weekly_rankings[week_cols[0]] - weekly_rankings[week_cols[-1]]
        ).astype("Int64")
    else:
        weekly_rankings["Season_Change"] = pd.Series(
            pd.NA, index=weekly_rankings.index, dtype="Int64"
        )

    # Latest week movement metrics to merge onto FBS_Rankings
    latest_col = week_cols[-1]
    movers = pd.DataFrame({"Team_ID": fbs_ratings["Team_ID"]})
    movers["Rank"] = weekly_rankings[latest_col]
    if len(week_cols) >= 2:
        prev_col = week_cols[-2]
        movers["Prev_Rank"] = weekly_rankings[prev_col]
        movers["Rank_Change"] = (movers["Prev_Rank"] - movers["Rank"]).astype("Int64")
        movers["Rating_Change"] = np.round(
            fbs_ratings[latest_col] - fbs_ratings[prev_col], 2
        )
    else:
        movers["Prev_Rank"] = pd.Series(pd.NA, index=movers.index, dtype="Int64")
        movers["Rank_Change"] = pd.Series(pd.NA, index=movers.index, dtype="Int64")
        movers["Rating_Change"] = np.nan

    # Sort Weekly_Rankings to match FBS_Rankings order (Top 25 at the top)
    weekly_rankings["_sort_rating"] = fbs_ratings[latest_col]
    sort_cols = [latest_col, "_sort_rating"] + (
        ["Team"] if "Team" in weekly_rankings.columns else []
    )
    sort_asc = [True, False] + ([True] if "Team" in weekly_rankings.columns else [])
    weekly_rankings = (
        weekly_rankings.sort_values(sort_cols, ascending=sort_asc)
        .drop(columns=["_sort_rating"])
        .reset_index(drop=True)
    )

    return weekly_rankings, movers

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

    # 7. Solve Whole-Season Static Elo cumulatively for each week snapshot
    team_ids = teams_df["Team_ID"].tolist()
    initial_ratings = teams_df["Initial_Rating"].to_numpy(dtype=float)
    week_specs = build_week_specs(games_df)

    weekly_df = teams_df[["Team_ID", "Team", "Conference", "Tier"]].copy()
    weekly_df["Preseason"] = np.round(initial_ratings, 2)

    latest_ratings = initial_ratings.copy()
    for stype, wk, col_name in week_specs:
        mask = (games_df["Season_Type"] < stype) | (
            (games_df["Season_Type"] == stype) & (games_df["Week"] <= wk)
        )
        latest_ratings = solve_static_elo(team_ids, initial_ratings, games_df.loc[mask])
        weekly_df[col_name] = np.round(latest_ratings, 2)

    weekly_df["Current_Rating"] = np.round(latest_ratings, 2)
    
    valid_all = games_df.dropna(subset=["Points_For", "Points_Against"])
    unique_all = valid_all.drop_duplicates(subset=["Game_ID"]) if "Game_ID" in valid_all.columns else valid_all
    teams_df["Team_HFA"] = np.round(compute_team_hfa(team_ids, unique_all), 2)

    # 8. Build FBS_Rankings DataFrame (FBS teams only, sorted by Current_Rating)
    fbs_only = teams_df[teams_df["Division"] == "FBS"].copy()
    week_cols = [spec[0] for spec in week_specs]
    weekly_rankings_df, movers_df = build_weekly_rankings(
        teams_df=teams_df,
        weekly_df=weekly_df,
        fbs_team_ids=fbs_only["Team_ID"],
        week_cols=week_cols,
    )
    
    # Drop any existing Rank column so the merged Rank matches Weekly_Rankings exactly
    fbs_only = fbs_only.drop(columns=["Rank"], errors="ignore").merge(
        movers_df, on="Team_ID", how="left"
    )
    fbs_only = fbs_only.sort_values(
        by=["Rank", "Rating"], ascending=[True, False]
    ).reset_index(drop=True)
    base_cols = ["Team_ID", "Team", "Conference", "Tier", "Wins", "Losses", "Team_HFA", "Initial_Rating"]
    fbs_rankings_df = fbs_only[base_cols].merge(
        weekly_df[["Team_ID", "Current_Rating"]], on="Team_ID", how="left"
    )
    fbs_rankings_df["Record"] = (
        fbs_rankings_df["Wins"].astype(str) + "-" + fbs_rankings_df["Losses"].astype(str)
    )
    fbs_rankings_df["Rating_Change"] = np.round(
        fbs_rankings_df["Current_Rating"] - fbs_rankings_df["Initial_Rating"], 2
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
    final_cols = [
        "Rank",
        "Prev_Rank",
        "Rank_Change",
        # ...your existing team/record columns (e.g., "Team_ID", "Team", "Conference", "Wins", "Losses")...
        "Rating",
        "Rating_Change",
        "Team_HFA",
        # ...any remaining columns...
    ]
    final_cols = [
        "Rank",
        "Prev_Rank",
        "Rank_Change",
        "Team_ID",
        "Team",
        "Conference",
        "Tier",
        "Record",
        "Wins",
        "Losses",
        "Rating",
        "Rating_Change",
        "Team_HFA",
        "Initial_Rating",
        "Current_Rating",
        "Rating_Change",
    ]
    fbs_rankings_df = fbs_rankings_df[final_cols]

    # 9. Save all 5 tabs back to fbs_games.xlsx
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        games_df.to_excel(writer, sheet_name="Games", index=False)
        fbs_rankings_df.to_excel(writer, sheet_name="FBS_Rankings", index=False)
        weekly_df.to_excel(writer, sheet_name="Weekly_Ratings", index=False)
        weekly_rankings_df.to_excel(writer, sheet_name="Weekly_Rankings", index=False)
        teams_df.to_excel(writer, sheet_name="Teams", index=False)
        tier_config_df.to_excel(writer, sheet_name="Tier_Config", index=False)
        style_workbook(writer)

    print(f"\nWorkbook updated successfully: {EXCEL_FILE}")
    print(
        f"Static Elo solved across {len(week_specs)} week snapshots "
        f"(K_PRIOR={K_PRIOR}, HFA_BASE={HFA_BASE}, HFA_SCALE={HFA_SCALE}, HFA_MOV_WEIGHT={HFA_MOV_WEIGHT})."
    )
    print("\nTop 10 FBS Teams:")
    print(
        fbs_rankings_df.head(10)[
            ["Rank", "Team", "Conference", "Record", "Current_Rating"]
        ].to_string(index=False)
    )


if __name__ == "__main__":
    main()