"""
NBA Free-Agency Data Cleanup
============================
Cleans "Final_NBA_Analysis_ready.xlsx" by:
  1. Standardizing team names to the 28 official franchise names
  2. Fixing known Year-field typos
  3. Removing duplicate team rows within each (ID, Player, Year) block,
     while leaving 3 known-corrupted blocks untouched (see EXCLUDED_GROUPS)

Usage:
    python clean_nba_data.py input.xlsx output.xlsx

Requires: pandas, openpyxl
"""

import sys
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font

# ---------------------------------------------------------------------------
# 1. TEAM NAME STANDARDIZATION MAP
#    Maps every raw spelling/format found in the file to one canonical name.
#    Washington and Toronto never appear anywhere in the data (the dataset's
#    "State Option" column requires a real US state, and DC/Toronto aren't
#    states), so 28 teams is the correct, complete set.
# ---------------------------------------------------------------------------
TEAM_NAME_MAP = {
    'Atlanta': 'Atlanta Hawks', 'Atlanta Hawks': 'Atlanta Hawks',
    'Boston': 'Boston Celtics', 'Boston ': 'Boston Celtics', 'Boston Celtics': 'Boston Celtics',
    'Brooklyn': 'Brooklyn Nets', 'Brooklyn Nets': 'Brooklyn Nets',
    'Charlotte': 'Charlotte Hornets', 'Charlotte ': 'Charlotte Hornets', 'Charlotte Hornets': 'Charlotte Hornets',
    'Chicago': 'Chicago Bulls', 'Chicago ': 'Chicago Bulls', 'Chicago Bulls': 'Chicago Bulls',
    'Cleveland': 'Cleveland Cavaliers', 'Cleveland ': 'Cleveland Cavaliers', 'Cleveland Cavaliers': 'Cleveland Cavaliers',
    'Dallas': 'Dallas Mavericks', 'Dallas ': 'Dallas Mavericks', 'Dallas Mavericks': 'Dallas Mavericks',
    'Denver': 'Denver Nuggets', 'Denver ': 'Denver Nuggets', 'Denver Nuggets': 'Denver Nuggets',
    'Detriot': 'Detroit Pistons', 'Detriot ': 'Detroit Pistons', 'Detroit Pistons': 'Detroit Pistons',
    'Golden State': 'Golden State Warriors', 'Golden State ': 'Golden State Warriors', 'Golden State Warriors': 'Golden State Warriors',
    'Houston': 'Houston Rockets', 'Houston ': 'Houston Rockets', 'Houston Rockets': 'Houston Rockets',
    'Indiana': 'Indiana Pacers', 'Indiana ': 'Indiana Pacers', 'Indiana Pacers': 'Indiana Pacers',
    'LA Clippers': 'LA Clippers', 'LA Clippers ': 'LA Clippers',
    'LA Lakers': 'Los Angeles Lakers', 'LA Lakers ': 'Los Angeles Lakers', 'Los Angeles Lakers': 'Los Angeles Lakers',
    'Memphis': 'Memphis Grizzlies', 'Memphis ': 'Memphis Grizzlies', 'Memphis Grizzlies': 'Memphis Grizzlies',
    'Miami': 'Miami Heat', 'Miami ': 'Miami Heat', 'Miami Heat': 'Miami Heat',
    'Milwaukee': 'Milwaukee Bucks', 'Milwaukee Bucks': 'Milwaukee Bucks',
    'Minnesota': 'Minnesota Timberwolves', 'Minnesota ': 'Minnesota Timberwolves', 'Minnesota Timberwolves': 'Minnesota Timberwolves',
    'New Orleans': 'New Orleans Pelicans', 'New Orleans ': 'New Orleans Pelicans', 'New Orleans Pelicans': 'New Orleans Pelicans',
    'New York Knicks': 'New York Knicks', 'New York Knicks ': 'New York Knicks',
    'Ok City': 'Oklahoma City Thunder', 'Ok City ': 'Oklahoma City Thunder', 'Oklahoma City Thunder': 'Oklahoma City Thunder',
    'Orlando': 'Orlando Magic', 'Orlando ': 'Orlando Magic', 'Orlando Magic': 'Orlando Magic',
    'Philly': 'Philadelphia 76ers', 'Philly ': 'Philadelphia 76ers', 'Philadelphia 76ers': 'Philadelphia 76ers',
    'Phoenix': 'Phoenix Suns', 'Phoenix ': 'Phoenix Suns', 'Phoenix Suns': 'Phoenix Suns',
    'Portland': 'Portland Trail Blazers', 'Portland ': 'Portland Trail Blazers',
    'Sacramento': 'Sacramento Kings', 'Sacramento ': 'Sacramento Kings',
    'San Antonio': 'San Antonio Spurs', 'San Antonio ': 'San Antonio Spurs',
    'Utah': 'Utah Jazz', 'Utah ': 'Utah Jazz',
}

# ---------------------------------------------------------------------------
# 2. KNOWN YEAR-FIELD TYPOS
#    {excel_row_number_in_ORIGINAL_file: corrected_value}
#    These typos split a row off into its own orphan 1-row group.
# ---------------------------------------------------------------------------
YEAR_TYPO_FIXES = {
    10387: '2017/18',   # was '2017/318'  (Iman Shumpert)
    22615: '2021/22',   # was '\2021/22'  (Reggie Perry)
    22617: '2021/22',   # was '\2021/22'  (Reggie Perry)
}

# ---------------------------------------------------------------------------
# 3. GROUPS TO EXCLUDE FROM DEDUPLICATION
#    (ID, Year) pairs where the ENTIRE Team column is corrupted (every row
#    shows the same wrong team, e.g. "Orlando", while Team Number/State Option
#    are also unreliable). Deduplicating these would wrongly delete 27 of 28
#    legitimate rows. Left untouched -- flagged for manual re-sourcing instead.
# ---------------------------------------------------------------------------
EXCLUDED_GROUPS = {
    (203, '2019/20'),   # Jahlil Okafor
    (540, '2021/22'),   # Yuta Watanabe
    (541, '2020/21'),   # Zach Collins
}


def clean_workbook(input_path: str, output_path: str, sheet_name: str = 'Sheet1'):
    wb = load_workbook(input_path)
    ws = wb[sheet_name]

    headers = [c.value for c in ws[1]]
    id_col = headers.index('ID')
    player_col = headers.index('Player')
    team_col = headers.index('Team')
    year_col = headers.index('Year')

    col_widths = {k: v.width for k, v in ws.column_dimensions.items()}

    # --- Step A: standardize Team names + fix Year typos (in place, on live sheet) ---
    for row in range(2, ws.max_row + 1):
        cur_team = ws.cell(row=row, column=team_col + 1).value
        new_team = TEAM_NAME_MAP.get(cur_team)
        if new_team is not None and new_team != cur_team:
            ws.cell(row=row, column=team_col + 1, value=new_team)

        if row in YEAR_TYPO_FIXES:
            ws.cell(row=row, column=year_col + 1, value=YEAR_TYPO_FIXES[row])

    # --- Step B: read all rows into memory for fast filtering ---
    data = list(ws.iter_rows(values_only=True))
    header = data[0]
    body = data[1:]  # body[i] corresponds to excel row i+2

    # --- Step C: drop duplicate Team rows within each (ID, Player, Year) group ---
    # Keep the FIRST occurrence of each team in a group; drop later repeats.
    # This single rule handles both a lone repeated team (e.g. "Atlanta twice")
    # and a fully re-pasted 28-row block, at any offset.
    seen_per_group = {}
    rows_to_delete = set()
    for i, row in enumerate(body):
        excel_row = i + 2
        pid, player, year, team = row[id_col], row[player_col], row[year_col], row[team_col]

        if (pid, year) in EXCLUDED_GROUPS:
            continue

        key = (pid, player, year)
        seen = seen_per_group.setdefault(key, set())
        if team in seen:
            rows_to_delete.add(excel_row)
        else:
            seen.add(team)

    keep_body = [row for i, row in enumerate(body) if (i + 2) not in rows_to_delete]

    print(f"Original rows: {len(body)}")
    print(f"Duplicate rows removed: {len(rows_to_delete)}")
    print(f"Final rows: {len(keep_body)}")

    # --- Step D: write cleaned data to a fresh workbook (fast, avoids row-by-row deletes) ---
    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = sheet_name

    out_ws.append(header)
    for c in out_ws[1]:
        c.font = Font(name='Calibri', bold=True, size=11)

    for row in keep_body:
        out_ws.append(row)

    for col, width in col_widths.items():
        out_ws.column_dimensions[col].width = width

    out_wb.save(output_path)
    print(f"Saved cleaned file to: {output_path}")


if __name__ == '__main__':
    if len(sys.argv) != 3:
        print("Usage: python clean_nba_data.py <input.xlsx> <output.xlsx>")
        sys.exit(1)
    clean_workbook(sys.argv[1], sys.argv[2])
