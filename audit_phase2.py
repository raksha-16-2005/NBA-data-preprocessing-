"""
Phase 2: Deeper pattern analysis - understand the row-leakage mechanism.
Hypothesis: For each ID with problems, orphan rows (1-3 rows with wrong year) 
leak from one year to another, AND the donor year is missing those exact states.
"""
import pandas as pd
import json

FILE = "/Users/apple/Desktop/dataset cleaning /NBA_Analysis_flagged.xlsx"
df = pd.read_excel(FILE, sheet_name='Data')
df['State Option'] = df['State Option'].astype(str).str.strip()

# Get canonical states from a clean group
grp = df.groupby(['ID', 'Player', 'Year'])
canonical_states = set()
for k, v in grp:
    if len(v) == 28:
        canonical_states = set(v['State Option'].unique())
        break

# Get all bad groups
bad_groups = {}
for k, v in grp:
    if len(v) != 28:
        bad_groups[k] = v

# Group bad blocks by player ID
from collections import defaultdict
by_id = defaultdict(list)
for k, v in bad_groups.items():
    pid, player, year = k
    by_id[pid].append({
        'key': k,
        'player': player,
        'year': year,
        'rows': len(v),
        'states': set(v['State Option'].unique()),
        'missing': canonical_states - set(v['State Option'].unique()),
        'state_counts': v['State Option'].value_counts().to_dict(),
        'prev_state': v['Previous State'].iloc[0],
        'data': v,
    })

print("=== IDs WITH PAIRED BAD BLOCKS (orphan + donor pattern) ===\n")
paired = 0
unpaired = 0

paired_fixes = []

for pid, blocks in sorted(by_id.items()):
    if len(blocks) == 1:
        continue
    
    # Sort blocks: small ones (orphans) first
    blocks.sort(key=lambda b: b['rows'])
    
    print(f"--- ID={pid}, Player={blocks[0]['player']} ---")
    for b in blocks:
        dup_states = {s: c for s, c in b['state_counts'].items() if c > 1}
        print(f"  Year={b['year']}, rows={b['rows']}, prev_state={b['prev_state']}, "
              f"missing={sorted(b['missing'])}, dupes={dup_states}")
    
    # Check if orphan states fill the donor's missing states
    if len(blocks) == 2:
        orphan, donor = blocks[0], blocks[1]
        orphan_states = orphan['states']
        donor_missing = donor['missing']
        
        # Do the orphan's unique states match what's missing from the donor?
        if orphan_states.issubset(donor_missing) or orphan_states == donor_missing:
            print(f"  >>> MATCH: Orphan states {sorted(orphan_states)} fill donor missing {sorted(donor_missing)}")
            paired += 1
            paired_fixes.append({
                'id': pid,
                'player': orphan['player'],
                'orphan_year': orphan['year'],
                'donor_year': donor['year'],
                'orphan_rows': orphan['rows'],
                'donor_rows': donor['rows'],
                'orphan_states': sorted(orphan_states),
                'donor_missing': sorted(donor_missing),
                'orphan_prev_state': orphan['prev_state'],
                'donor_prev_state': donor['prev_state'],
            })
        else:
            print(f"  >>> PARTIAL: Orphan states {sorted(orphan_states)} vs donor missing {sorted(donor_missing)}")
            unpaired += 1
    elif len(blocks) == 3:
        # Vucevic-type situation
        print(f"  >>> MULTI-BLOCK case")
        unpaired += 1
    print()

print(f"\n=== PAIRED (orphan fills donor): {paired} ===")
print(f"=== UNPAIRED or MULTI: {unpaired} ===")

# Now check IDs with single bad blocks (no pair)
print("\n=== IDs WITH SINGLE BAD BLOCK (no pair) ===")
singles = []
for pid, blocks in sorted(by_id.items()):
    if len(blocks) == 1:
        b = blocks[0]
        dup_states = {s: c for s, c in b['state_counts'].items() if c > 1}
        print(f"  ID={pid}, Player={b['player']}, Year={b['year']}, rows={b['rows']}, "
              f"prev_state={b['prev_state']}, missing={sorted(b['missing'])}, dupes={dup_states}")
        singles.append(b)

print(f"\nTotal single bad blocks: {len(singles)}")

# Look at the "clean" groups that have wrong states (from Phase 1)
print("\n=== 'CLEAN' GROUPS WITH WRONG STATES (28 rows but wrong content) ===")
for k, v in grp:
    if len(v) == 28:
        states = set(v['State Option'].unique())
        if states != canonical_states:
            print(f"  {k}: present={sorted(states)}")
            extra = states - canonical_states
            missing_s = canonical_states - states
            print(f"    extra: {sorted(extra)}, missing: {sorted(missing_s)}")

# Save paired fixes for the reconstruction script
with open("/Users/apple/Desktop/dataset cleaning /paired_fixes.json", 'w') as f:
    json.dump(paired_fixes, f, indent=2, default=str)

print(f"\nPaired fixes written to paired_fixes.json ({len(paired_fixes)} pairs)")

# === Also check what teams are in each multi-team state ===
print("\n=== TEAMS BY STATE (to understand duplicates) ===")
team_state = df[['Team', 'State Option']].drop_duplicates().sort_values(['State Option', 'Team'])
for state in sorted(df['State Option'].unique()):
    teams = team_state[team_state['State Option'] == state]['Team'].tolist()
    if len(teams) > 1:
        print(f"  {state}: {teams}")
