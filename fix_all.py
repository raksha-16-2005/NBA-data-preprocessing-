"""
Complete NBA Dataset Reconstruction — FINAL VERSION
=====================================================
Correctly handles the Chosen column (state name, not 0/1).
"""

import pandas as pd
import numpy as np
from collections import defaultdict

FILE = "/Users/apple/Desktop/dataset cleaning /NBA_Analysis_flagged.xlsx"
OUTPUT = "/Users/apple/Desktop/dataset cleaning /NBA_Analysis_cleaned.xlsx"

# ================================================================
# LOAD
# ================================================================
print("Loading data...")
df = pd.read_excel(FILE, sheet_name='Data')
df['State Option'] = df['State Option'].astype(str).str.strip()
if 'Previous State' in df.columns:
    df['Previous State'] = df['Previous State'].astype(str).str.strip()
# Normalize Chosen column whitespace
df['Chosen'] = df['Chosen'].astype(str).str.strip()
print(f"Loaded {len(df)} rows")

# ================================================================
# CANONICAL STRUCTURE
# ================================================================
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
CANONICAL_STATES = sorted(CANONICAL.keys())
CANONICAL_TEAMS = []
for state in CANONICAL_STATES:
    for team in CANONICAL[state]:
        CANONICAL_TEAMS.append((state, team))
assert len(CANONICAL_TEAMS) == 28

# Team number lookup
team_number_lookup = {}
for _, row in df[['Team', 'Team Number']].drop_duplicates().iterrows():
    team_number_lookup[row['Team']] = row['Team Number']

# Player-level columns vs macro columns
player_cols = {'ID', 'Player', 'Start Year', 'Previous State', 'Team', 'Team Number',
               'Year', 'State Option', 'Chosen', 'Data_Quality_Flag'}
macro_cols = [c for c in df.columns if c not in player_cols]

# Macro lookup: (State, Year) -> {col: val}
print("Building macro lookup...")
macro_lookup = {}
for _, row in df.iterrows():
    key = (row['State Option'], row['Year'])
    if key not in macro_lookup:
        macro_lookup[key] = {c: row[c] for c in macro_cols}

# ================================================================
# UNDERSTAND CHOSEN COLUMN
# ================================================================
# Chosen = state_name when player chose that state, "xxx" otherwise
# Edge cases: "Chicago", "Orlando", "Denver" (city names instead of states)
# Also: NaN, "XXX"

# Build a lookup of which chosen values map to which states
CHOSEN_TO_STATE = {
    'Chicago': 'Illinois',
    'Orlando': 'Florida',
    'Denver': 'Colorado',
}

def get_chosen_state(block_df):
    """Extract the chosen state from a block's Chosen column."""
    for _, row in block_df.iterrows():
        chosen_val = str(row['Chosen']).strip()
        if chosen_val in ('xxx', 'XXX', 'nan', '', 'None'):
            continue
        # It's a chosen value - could be a state name or city name
        if chosen_val in CANONICAL_STATES:
            return chosen_val
        elif chosen_val in CHOSEN_TO_STATE:
            return CHOSEN_TO_STATE[chosen_val]
        elif chosen_val == 'Utah':
            return 'Utah'
    return None  # No valid chosen found

def get_chosen_team(block_df):
    """Get the specific team that was chosen."""
    for _, row in block_df.iterrows():
        chosen_val = str(row['Chosen']).strip()
        if chosen_val in ('xxx', 'XXX', 'nan', '', 'None'):
            continue
        return row['Team']
    return None

# ================================================================
# IDENTIFY ALL PROBLEMS
# ================================================================
grp = df.groupby(['ID', 'Player', 'Year'])

def is_correct_block(v):
    if len(v) != 28:
        return False
    team_set = set(zip(v['State Option'], v['Team']))
    canonical_set = set(CANONICAL_TEAMS)
    return team_set == canonical_set

bad_keys = []
bad_groups = {}
for k, v in grp:
    if not is_correct_block(v):
        bad_keys.append(k)
        bad_groups[k] = v

print(f"Total groups: {grp.ngroups}")
print(f"Bad groups: {len(bad_keys)}")

# ================================================================
# CATEGORIZE
# ================================================================
by_id = defaultdict(list)
for k in bad_keys:
    pid, player, year = k
    v = bad_groups[k]
    by_id[pid].append({
        'key': k, 'player': player, 'year': year,
        'rows': len(v), 'data': v,
    })

# Also find collapsed groups (28 rows but wrong states)
for k, v in grp:
    if k not in bad_groups:
        if len(v) == 28:
            states = set(v['State Option'].unique())
            if len(states) != 21:
                pid, player, year = k
                by_id[pid].append({
                    'key': k, 'player': player, 'year': year,
                    'rows': len(v), 'data': v,
                    'collapsed': True,
                })

# Name variants to merge
NAME_MERGE = {
    'Danuel House Jr.': 'Danuel House',
    'Dennis Schroeder': 'Dennis Schröder',
}

# ================================================================
# BUILD BLOCK
# ================================================================
def build_block(player_id, player_name, year, prev_state, start_year, chosen_state, chosen_team):
    """Build a complete 28-row block with correct Chosen values."""
    rows = []
    for state, team in CANONICAL_TEAMS:
        # Determine Chosen value
        if state == chosen_state and team == chosen_team:
            chosen_val = chosen_state
        elif state == chosen_state and chosen_team is None:
            # If we know the state but not the team, mark the first team in that state
            chosen_val = chosen_state
        else:
            chosen_val = 'xxx'
        
        row = {
            'ID': player_id,
            'Player': player_name,
            'Start Year': start_year,
            'Previous State': prev_state,
            'Team': team,
            'Team Number': team_number_lookup.get(team, np.nan),
            'Year': year,
            'State Option': state,
            'Chosen': chosen_val,
        }
        mk = (state, year)
        if mk in macro_lookup:
            row.update(macro_lookup[mk])
        else:
            for c in macro_cols:
                row[c] = np.nan
        rows.append(row)
    
    return rows

# ================================================================
# FIX ALL PROBLEMS
# ================================================================
rows_to_delete = set()
rows_to_add = []
correction_log = []

print("\n=== Applying fixes ===")

for pid, blocks in sorted(by_id.items()):
    blocks.sort(key=lambda b: b['rows'])
    
    orphans = [b for b in blocks if b['rows'] <= 5 and not b.get('collapsed')]
    donors = [b for b in blocks if b['rows'] > 5 and not b.get('collapsed')]
    collapsed_blocks = [b for b in blocks if b.get('collapsed')]
    
    # --- Collapsed ---
    for b in collapsed_blocks:
        v = b['data']
        first = v.iloc[0]
        prev_state = str(first['Previous State']).strip()
        start_year = first['Start Year']
        chosen_state = get_chosen_state(v)
        chosen_team = get_chosen_team(v)
        
        for idx in v.index:
            rows_to_delete.add(idx)
        
        new_rows = build_block(pid, b['player'], b['year'], prev_state, start_year,
                                chosen_state, chosen_team)
        rows_to_add.extend(new_rows)
        
        correction_log.append({
            'ID': pid, 'Player': b['player'], 'Year': b['year'],
            'Fix': f'COLLAPSED: All rows had state "{sorted(set(v["State Option"]))}", rebuilt 28 rows',
            'Chosen State': chosen_state, 'Chosen Team': chosen_team,
            'Rows Removed': len(v), 'Rows Added': 28,
        })
        print(f"  COLLAPSED ID={pid} {b['player']} {b['year']}: rebuilt (chosen={chosen_state}/{chosen_team})")
    
    # --- Orphans: delete ---
    for b in orphans:
        for idx in b['data'].index:
            rows_to_delete.add(idx)
        
        correction_log.append({
            'ID': pid, 'Player': b['player'], 'Year': b['year'],
            'Fix': f'ORPHAN: Deleted {b["rows"]} orphan fragment rows',
            'Rows Removed': b['rows'], 'Rows Added': 0,
        })
        print(f"  ORPHAN ID={pid} {b['player']} {b['year']}: deleted {b['rows']} rows")
    
    # --- Donors: rebuild ---
    for b in donors:
        v = b['data']
        first = v.iloc[0]
        prev_state = str(first['Previous State']).strip()
        start_year = first['Start Year']
        chosen_state = get_chosen_state(v)
        chosen_team = get_chosen_team(v)
        
        for idx in v.index:
            rows_to_delete.add(idx)
        
        new_rows = build_block(pid, b['player'], b['year'], prev_state, start_year,
                                chosen_state, chosen_team)
        rows_to_add.extend(new_rows)
        
        correction_log.append({
            'ID': pid, 'Player': b['player'], 'Year': b['year'],
            'Fix': f'DONOR: Rebuilt from {b["rows"]} rows to 28',
            'Chosen State': chosen_state, 'Chosen Team': chosen_team,
            'Rows Removed': b['rows'], 'Rows Added': 28,
        })
        print(f"  DONOR ID={pid} {b['player']} {b['year']}: rebuilt (chosen={chosen_state}/{chosen_team})")

# --- Name variants ---
print("\n--- Name variants ---")
for wrong_name, right_name in NAME_MERGE.items():
    wrong_df = df[df['Player'] == wrong_name]
    if len(wrong_df) > 0:
        already_deleted = sum(1 for idx in wrong_df.index if idx in rows_to_delete)
        remaining = len(wrong_df) - already_deleted
        for idx in wrong_df.index:
            if idx not in rows_to_delete:
                rows_to_delete.add(idx)
        
        correction_log.append({
            'ID': wrong_df['ID'].iloc[0], 'Player': f'{wrong_name} -> {right_name}',
            'Year': 'ALL',
            'Fix': f'NAME VARIANT: Deleted "{wrong_name}" ({remaining} rows), keeping "{right_name}"',
            'Rows Removed': remaining, 'Rows Added': 0,
        })
        print(f"  Deleted '{wrong_name}' ({remaining} remaining rows), keeping '{right_name}'")

# ================================================================
# APPLY
# ================================================================
print(f"\n=== Applying {len(rows_to_delete)} deletions and {len(rows_to_add)} additions ===")

df_clean = df.drop(index=list(rows_to_delete))
print(f"After drops: {len(df_clean)} rows")

if rows_to_add:
    df_add = pd.DataFrame(rows_to_add)
    for col in df_clean.columns:
        if col not in df_add.columns:
            df_add[col] = np.nan
    df_add = df_add[[c for c in df_clean.columns if c in df_add.columns]]
    df_clean = pd.concat([df_clean, df_add], ignore_index=True)
    print(f"After adds: {len(df_clean)} rows")

# Normalize player names (accents/special characters)
name_normalizations = {
    'Boban Marjanović': 'Boban Marjanovic',
    'Dario Šarić': 'Dario Saric',
    'Nikola Jokić': 'Nikola Jokic',
}
for old_name, new_name in name_normalizations.items():
    mask = df_clean['Player'] == old_name
    if mask.any():
        df_clean.loc[mask, 'Player'] = new_name
        print(f"Normalized '{old_name}' -> '{new_name}' ({mask.sum()} rows)")

# Normalize Vucevic name
vuc_mask = df_clean['Player'].str.contains('Vu[cč]', regex=True, na=False)
df_clean.loc[vuc_mask, 'Player'] = 'Nikola Vucevic'
if vuc_mask.sum() > 0:
    print(f"Normalized {vuc_mask.sum()} Vucevic rows")

# Remove Data_Quality_Flag
if 'Data_Quality_Flag' in df_clean.columns:
    df_clean = df_clean.drop(columns=['Data_Quality_Flag'])

# Sort
df_clean = df_clean.sort_values(['ID', 'Year', 'State Option', 'Team']).reset_index(drop=True)

# ================================================================
# VALIDATE
# ================================================================
print(f"\n=== VALIDATION ===")
grp2 = df_clean.groupby(['ID', 'Player', 'Year'])
total_groups = grp2.ngroups
bad_count = 0

for k, v in grp2:
    if not is_correct_block(v):
        bad_count += 1
        if bad_count <= 5:
            print(f"  BAD: {k}: {len(v)} rows")

print(f"Total groups: {total_groups}")
print(f"Bad groups remaining: {bad_count}")

# Validate Chosen column
chosen_ok = 0
chosen_bad = 0
chosen_issues = []
for k, v in grp2:
    chosen_vals = v[~v['Chosen'].isin(['xxx', 'XXX'])]
    n_chosen = len(chosen_vals)
    if n_chosen == 1:
        # Verify chosen state matches
        cv = chosen_vals.iloc[0]
        chosen_val = str(cv['Chosen']).strip()
        state = str(cv['State Option']).strip()
        if chosen_val == state or CHOSEN_TO_STATE.get(chosen_val) == state:
            chosen_ok += 1
        else:
            chosen_bad += 1
            chosen_issues.append(f"  {k}: Chosen={chosen_val} but State={state}")
    elif n_chosen == 0:
        chosen_bad += 1
        if len(chosen_issues) < 10:
            chosen_issues.append(f"  {k}: NO chosen value (all xxx)")
    else:
        # Multi-team state chosen: acceptable if same state
        states = chosen_vals['State Option'].unique()
        if len(states) == 1:
            chosen_ok += 1
        else:
            chosen_bad += 1
            chosen_issues.append(f"  {k}: Multiple chosen states: {states}")

print(f"Chosen OK: {chosen_ok}")
print(f"Chosen issues: {chosen_bad}")
if chosen_issues:
    for ci in chosen_issues[:10]:
        print(ci)

# Check name variants
for wrong_name in NAME_MERGE:
    n = (df_clean['Player'] == wrong_name).sum()
    if n > 0:
        print(f"WARNING: '{wrong_name}' still has {n} rows!")

# ================================================================
# SAVE
# ================================================================
print(f"\n=== SAVING ===")
log_df = pd.DataFrame(correction_log)

with pd.ExcelWriter(OUTPUT, engine='openpyxl') as writer:
    df_clean.to_excel(writer, sheet_name='Data', index=False)
    log_df.to_excel(writer, sheet_name='Correction_Log', index=False)

print(f"Saved to: {OUTPUT}")
print(f"  Data: {len(df_clean)} rows, {total_groups} player-year groups")
print(f"  Correction Log: {len(correction_log)} entries")

expected = total_groups * 28
print(f"\n=== FINAL ===")
print(f"Expected: {expected}, Actual: {len(df_clean)}, Match: {len(df_clean) == expected}")
print(f"Bad groups: {bad_count}")
print(f"Chosen OK: {chosen_ok}, Chosen issues: {chosen_bad}")
