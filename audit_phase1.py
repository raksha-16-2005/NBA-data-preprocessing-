"""
Phase 1: Comprehensive audit of NBA_Analysis_flagged.xlsx
- Understand column structure
- Identify the canonical 28 states
- Categorize all problematic (ID, Year) blocks
- Output full diagnostics
"""
import pandas as pd
import numpy as np
import json

FILE = "/Users/apple/Desktop/dataset cleaning /NBA_Analysis_flagged.xlsx"

# Read all sheets
xls = pd.ExcelFile(FILE)
print("=== SHEETS ===")
print(xls.sheet_names)

df = pd.read_excel(FILE, sheet_name='Data')
print(f"\n=== DATA SHAPE: {df.shape} ===")
print(f"Columns ({len(df.columns)}):")
for c in df.columns:
    print(f"  {c}: dtype={df[c].dtype}, nulls={df[c].isna().sum()}, nunique={df[c].nunique()}")

# Strip whitespace from State Option
df['State Option'] = df['State Option'].astype(str).str.strip()

# === Identify canonical 28 states ===
# Find a "clean" player-year block with exactly 28 rows
grp = df.groupby(['ID', 'Player', 'Year'])
clean_groups = {k: v for k, v in grp if len(v) == 28}
sample_key = list(clean_groups.keys())[0]
canonical_states = sorted(clean_groups[sample_key]['State Option'].unique().tolist())
print(f"\n=== CANONICAL 28 STATES (from {sample_key}): ===")
for s in canonical_states:
    print(f"  {s}")
print(f"Count: {len(canonical_states)}")

# Verify all clean groups have the same 28 states
mismatches = 0
for k, v in clean_groups.items():
    states = sorted(v['State Option'].unique().tolist())
    if states != canonical_states:
        mismatches += 1
        if mismatches <= 5:
            print(f"  MISMATCH in {k}: {set(states) - set(canonical_states)} extra, {set(canonical_states) - set(states)} missing")
print(f"Clean groups with different states: {mismatches} / {len(clean_groups)}")

# === Categorize bad groups ===
bad_groups = {k: v for k, v in grp if len(v) != 28}
print(f"\n=== BAD GROUPS: {len(bad_groups)} ===")

categories = {
    'too_many_rows': [],      # > 28 rows
    'too_few_with_dupes': [],  # < 28 but has duplicate states (the main pattern)
    'too_few_no_dupes': [],    # < 28 and no duplicate states (genuinely missing)
    'vucevic_split': [],       # Nikola Vucevic name split
}

for k, v in sorted(bad_groups.items()):
    pid, player, year = k
    n = len(v)
    state_counts = v['State Option'].value_counts()
    has_dupes = (state_counts > 1).any()
    unique_states = set(v['State Option'].unique())
    missing_states = set(canonical_states) - unique_states
    extra_states = unique_states - set(canonical_states)
    
    chosen_vals = v[v['Chosen'] == 1]
    chosen_teams = chosen_vals['Team'].tolist() if len(chosen_vals) > 0 else []
    chosen_states = chosen_vals['State Option'].tolist() if len(chosen_vals) > 0 else []
    prev_state = v['Previous State'].iloc[0] if 'Previous State' in v.columns else 'N/A'
    
    info = {
        'key': f"ID={pid}, Player={player}, Year={year}",
        'rows': n,
        'unique_states': len(unique_states),
        'missing_states': sorted(missing_states),
        'extra_states': sorted(extra_states),
        'duplicate_states': {s: int(c) for s, c in state_counts.items() if c > 1},
        'chosen_teams': chosen_teams,
        'chosen_states': chosen_states,
        'prev_state': prev_state,
    }
    
    if n > 28:
        categories['too_many_rows'].append(info)
    elif has_dupes:
        categories['too_few_with_dupes'].append(info)
    else:
        categories['too_few_no_dupes'].append(info)

print(f"\n--- Too many rows (>28): {len(categories['too_many_rows'])} ---")
for info in categories['too_many_rows']:
    print(f"  {info['key']}: {info['rows']} rows, dupes={info['duplicate_states']}")

print(f"\n--- Too few with duplicate states: {len(categories['too_few_with_dupes'])} ---")
for info in categories['too_few_with_dupes']:
    print(f"  {info['key']}: {info['rows']} rows, dupes={info['duplicate_states']}, missing={info['missing_states']}")

print(f"\n--- Too few, no duplicate states: {len(categories['too_few_no_dupes'])} ---")
for info in categories['too_few_no_dupes']:
    print(f"  {info['key']}: {info['rows']} rows, missing={info['missing_states']}")

# === Check the duplicate-state pattern ===
# For the 27-row blocks with dupes, what's the common pattern?
print("\n=== DUPLICATE STATE PATTERN ANALYSIS ===")
dupe_patterns = {}
for info in categories['too_few_with_dupes']:
    pattern = tuple(sorted(info['duplicate_states'].items()))
    dupe_patterns[pattern] = dupe_patterns.get(pattern, 0) + 1
for pattern, count in sorted(dupe_patterns.items(), key=lambda x: -x[1]):
    print(f"  {dict(pattern)}: {count} occurrences")

# === Check Chosen column values across ALL data ===
print("\n=== CHOSEN COLUMN ANALYSIS ===")
print(f"Chosen values: {df['Chosen'].unique()}")
print(f"Chosen distribution: {df['Chosen'].value_counts().to_dict()}")

# For each bad group, show what team was 'Chosen'
print("\n=== ALL BAD GROUPS - FULL DETAIL ===")
for k, v in sorted(bad_groups.items()):
    pid, player, year = k
    n = len(v)
    chosen = v[v['Chosen'] == 1]
    if len(chosen) > 0:
        teams_chosen = chosen[['Team', 'State Option']].values.tolist()
    else:
        teams_chosen = "NONE"
    state_counts = v['State Option'].value_counts()
    dupes = {s: int(c) for s, c in state_counts.items() if c > 1}
    missing = sorted(set(canonical_states) - set(v['State Option'].unique()))
    print(f"  ID={pid} | {player} | {year} | rows={n} | chosen={teams_chosen} | prev_state={v['Previous State'].iloc[0]} | dupes={dupes} | missing={missing}")

# === Check for Danuel House / Dennis Schroder name issues ===
print("\n=== NAME VARIANT CHECK ===")
for name_part in ['House', 'Schr', 'Vuc', 'Vuč']:
    matches = df[df['Player'].str.contains(name_part, case=False, na=False)]['Player'].unique()
    if len(matches) > 0:
        print(f"  '{name_part}' matches: {matches}")
        for m in matches:
            sub = df[df['Player'] == m]
            years = sub.groupby('Year').size().to_dict()
            print(f"    {m}: {years}")

# === Check total unique players and years ===
print(f"\n=== SUMMARY ===")
print(f"Total rows: {len(df)}")
print(f"Unique IDs: {df['ID'].nunique()}")
print(f"Unique Players: {df['Player'].nunique()}")
print(f"Unique Years: {sorted(df['Year'].unique())}")
print(f"Total (ID, Year) groups: {grp.ngroups}")
print(f"Clean groups (28 rows): {len(clean_groups)}")
print(f"Bad groups (!=28 rows): {len(bad_groups)}")

# === Write detailed JSON for further processing ===
output = {
    'canonical_states': canonical_states,
    'bad_groups': []
}
for k, v in sorted(bad_groups.items()):
    pid, player, year = k
    chosen = v[v['Chosen'] == 1]
    output['bad_groups'].append({
        'id': int(pid),
        'player': player,
        'year': year,
        'rows': len(v),
        'prev_state': v['Previous State'].iloc[0],
        'chosen_team': chosen['Team'].iloc[0] if len(chosen) > 0 else None,
        'chosen_state': chosen['State Option'].iloc[0] if len(chosen) > 0 else None,
        'states_present': sorted(v['State Option'].unique().tolist()),
        'missing_states': sorted(set(canonical_states) - set(v['State Option'].unique())),
        'duplicate_states': {s: int(c) for s, c in v['State Option'].value_counts().items() if c > 1},
    })

with open("/Users/apple/Desktop/dataset cleaning /audit_results.json", 'w') as f:
    json.dump(output, f, indent=2, default=str)

print("\nAudit results written to audit_results.json")
