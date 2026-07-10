import pandas as pd
import numpy as np

CLEANED_FILE = "/Users/apple/Desktop/dataset cleaning /NBA_Analysis_cleaned.xlsx"

# 1. Load data
print("Loading cleaned dataset...")
df = pd.read_excel(CLEANED_FILE, sheet_name='Data')
print(f"Dataset shape: {df.shape}")

# 2. Define canonical structure
CANONICAL = {
    'Arizona': ['Phoenix Suns'],
    'California': ['LA Clippers', 'Golden State Warriors', 'Los Angeles Lakers', 'Sacramento Kings'],
    'Colorado': ['Denver Nuggets'],
    'Florida': ['Orlando Magic', 'Miami Heat'],
    'Georgia': ['Atlanta Hawks'],
    'Illinois': ['Chicago Bulls'],
    'Indiana': ['Indiana Pacers'],
    'Louisiana': ['New Orleans Pelicans'],
    'Massachusetts': ['Boston Celtics'],
    'Michigan': ['Detroit Pistons'],
    'Minnesota': ['Minnesota Timberwolves'],
    'New York': ['Brooklyn Nets', 'New York Knicks'],
    'North Carolina': ['Charlotte Hornets'],
    'Ohio': ['Cleveland Cavaliers'],
    'Oklahoma': ['Oklahoma City Thunder'],
    'Oregon': ['Portland Trail Blazers'],
    'Pennsylvania': ['Philadelphia 76ers'],
    'Tennessee': ['Memphis Grizzlies'],
    'Texas': ['San Antonio Spurs', 'Houston Rockets', 'Dallas Mavericks'],
    'Utah': ['Utah Jazz'],
    'Wisconsin': ['Milwaukee Bucks'],
}
CANONICAL_SET = set()
for state, teams in CANONICAL.items():
    for team in teams:
        CANONICAL_SET.add((state, team))

# 3. Group and check structure
print("\nChecking block structures...")
grp = df.groupby(['ID', 'Player', 'Year'])
print(f"Total groups found: {len(grp)}")

errors = []
for k, v in grp:
    if len(v) != 28:
        errors.append(f"Group {k} has {len(v)} rows instead of 28.")
    
    group_set = set(zip(v['State Option'].str.strip(), v['Team'].str.strip()))
    if group_set != CANONICAL_SET:
        missing = CANONICAL_SET - group_set
        extra = group_set - CANONICAL_SET
        errors.append(f"Group {k} has mismatched teams. Missing: {missing}, Extra: {extra}")

if not errors:
    print("SUCCESS: Every single player-year group has exactly 28 rows and the correct 28 teams!")
else:
    print(f"FAILED: Found {len(errors)} structural errors:")
    for err in errors[:10]:
        print(err)

# 4. Check for duplicate player names under different IDs or spellings
print("\nChecking for player name/ID anomalies...")
player_ids = df.groupby('Player')['ID'].nunique()
multi_id_players = player_ids[player_ids > 1]
if not multi_id_players.empty:
    print("WARNING: The following players are associated with multiple IDs:")
    print(multi_id_players)
else:
    print("OK: No player is associated with multiple IDs.")

id_players = df.groupby('ID')['Player'].nunique()
multi_name_ids = id_players[id_players > 1]
if not multi_name_ids.empty:
    print("WARNING: The following IDs are associated with multiple names:")
    for idx in multi_name_ids.index:
        names = df[df['ID'] == idx]['Player'].unique()
        print(f"  ID {idx} -> {names}")
else:
    print("OK: No ID has multiple player names.")

# Check for spelling variations like Schroder, House, Vucevic
print("\nChecking spelling variations of specific players...")
for part in ['Schr', 'House', 'Vuc']:
    matches = df[df['Player'].str.contains(part, case=False, na=False)]['Player'].unique()
    print(f"  Matches for '{part}': {matches}")

# 5. Check chosen column values
print("\nChecking Chosen column stats...")
chosen_counts = df['Chosen'].value_counts()
print("Chosen column distribution:")
print(chosen_counts)

# Let's inspect the specific cases mentioned in the prompt
print("\nChecking specific player cases flagged in the prompt:")
flagged_players = ["Danilo Gallinari", "De'Anthony Melton", "Doug McDermott", "Gorgui Dieng", "Hassan Whiteside", "Isaiah Thomas", "Dennis Schröder", "Danuel House", "Nikola Vucevic"]
for name in flagged_players:
    p_df = df[df['Player'] == name]
    if p_df.empty:
        print(f"  {name} is NOT found in the dataset.")
        continue
    years = p_df['Year'].unique()
    print(f"  {name} (ID: {p_df['ID'].iloc[0]}): found years {years}")
    for yr in years:
        yr_df = p_df[p_df['Year'] == yr]
        chosen_rows = yr_df[~yr_df['Chosen'].isin(['xxx', 'XXX'])]
        chosen_states = chosen_rows['Chosen'].tolist()
        chosen_teams = chosen_rows['Team'].tolist()
        print(f"    Year {yr}: {len(yr_df)} rows, Chosen value(s): {chosen_states} on Team(s) {chosen_teams}")

