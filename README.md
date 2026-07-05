# NBA Data Cleanup Scripts

Two scripts, run in either order (they're independent):

## 1. `generate_findings_report.py` — diagnose only, no changes
Scans the raw file and writes a multi-tab Excel report listing every issue
found (with exact row numbers), so you can review or fix things by hand.

```bash
pip install pandas openpyxl
python generate_findings_report.py Final_NBA_Analysis_ready.xlsx findings_report.xlsx
```

Tabs produced: `Summary`, `Full_Block_Duplicates`, `Single_Extra_Duplicates`,
`Corrupted_Team_Column`, `Incomplete_Groups`, `Team_Name_Mapping`.

## 2. `clean_nba_data.py` — actually applies the fixes
```bash
python clean_nba_data.py Final_NBA_Analysis_ready.xlsx Final_NBA_Analysis_cleaned.xlsx
```

What it does, in order:
1. **Standardizes Team names** to the 28 official franchise names using the
   `TEAM_NAME_MAP` dict at the top of the file (edit this if your data has
   other spellings).
2. **Fixes known Year typos** listed in `YEAR_TYPO_FIXES` (edit/extend if you
   find more — they show up as 1-row "orphan" groups).
3. **Removes duplicate team rows** within each `(ID, Player, Year)` group,
   keeping the first occurrence of each team and dropping later repeats.
   This single rule catches both a lone repeated team (e.g. "Atlanta twice")
   and an entire 28-row block that got pasted in again, at any offset.
4. **Skips 3 known-corrupted blocks** listed in `EXCLUDED_GROUPS` (every row
   shows the same wrong team name for the whole block) — deduplicating these
   would wrongly delete legitimate rows, so they're left untouched and
   should be re-sourced from your original data instead.

### Customizing
All three "known issues" lists (`TEAM_NAME_MAP`, `YEAR_TYPO_FIXES`,
`EXCLUDED_GROUPS`) are plain Python dicts/sets at the top of
`clean_nba_data.py` — edit them directly if you find more of the same kind
of issue, then re-run.

### Not handled by these scripts
- **112 groups with fewer than 28 rows**: genuinely missing data (never
  entered), not something a dedup script can fix.
- **Team Number 2 vs 3 swapped between eras** (old rows: 2=Brooklyn,
  3=Boston; newer rows: 2=Boston Celtics, 3=Brooklyn Nets). Check any
  formulas that key off Team Number rather than Team name.
