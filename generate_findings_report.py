"""
NBA Data Cleanup — Findings Report Generator
=============================================
Scans the RAW (uncleaned) file and produces a multi-tab Excel workbook
documenting every issue found, with exact row numbers, BEFORE any changes
are made. Useful for reviewing what clean_nba_data.py is about to do,
or for a fully manual cleanup instead of the automated script.

Usage:
    python generate_findings_report.py input.xlsx findings_report.xlsx

Requires: pandas, openpyxl
"""

import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from clean_nba_data import TEAM_NAME_MAP, EXCLUDED_GROUPS


def build_findings(input_path: str):
    df = pd.read_excel(input_path, sheet_name='Sheet1')
    df['excel_row'] = df.index + 2
    df['Team_clean'] = df['Team'].map(TEAM_NAME_MAP)

    groups = df.groupby(['ID', 'Player', 'Year'])
    sizes = groups.size()

    # 1. Full-block duplicates: group size is an exact multiple of 28
    full_dup = []
    for (pid, player, yr), sz in sizes[(sizes % 28 == 0) & (sizes > 28)].items():
        g = df[(df['ID'] == pid) & (df['Player'] == player) & (df['Year'] == yr)]
        rows = g['excel_row'].tolist()
        n_copies = sz // 28
        full_dup.append({
            'ID': pid, 'Player': player, 'Year': yr,
            'Total_Rows': sz, 'Copies_Found': n_copies,
            'Keep_Rows': f"{rows[0]}-{rows[27]}",
            'Delete_Rows': f"{rows[28]}-{rows[-1]}",
        })
    full_dup_df = pd.DataFrame(full_dup)

    # 2. Any duplicate team row inside a group (single extras, or
    #    partial-offset full-block dupes that aren't an exact multiple of 28)
    extra_dups = []
    for (pid, player, yr), g in groups:
        if (pid, yr) in EXCLUDED_GROUPS:
            continue
        vc = g['Team_clean'].value_counts()
        dupteams = vc[vc > 1]
        for t, c in dupteams.items():
            rows = g[g['Team_clean'] == t]['excel_row'].tolist()
            extra_dups.append({
                'ID': pid, 'Player': player, 'Year': yr, 'Group_Size': len(g),
                'Duplicated_Team': t, 'Times_Appears': c,
                'Excel_Rows': ', '.join(map(str, rows)),
                'Action': f"Keep row {rows[0]}, delete: {', '.join(map(str, rows[1:]))}",
            })
    extra_dup_df = pd.DataFrame(extra_dups)

    # 3. Corrupted team column (one team name fills >50% of a block)
    corrupt = []
    for (pid, player, yr), g in groups:
        vc = g['Team_clean'].value_counts()
        if len(g) >= 10 and vc.iloc[0] > len(g) / 2:
            corrupt.append({
                'ID': pid, 'Player': player, 'Year': yr,
                'Rows': f"{g['excel_row'].min()}-{g['excel_row'].max()}",
                'Issue': f"All {len(g)} rows show Team='{vc.index[0]}' -- Team Number "
                         f"still varies, so re-derive Team from Team Number if possible.",
            })
    corrupt_df = pd.DataFrame(corrupt)

    # 4. Incomplete groups (< 28 rows) -- genuinely missing data
    under = []
    for (pid, player, yr), sz in sizes[sizes < 28].items():
        under.append({'ID': pid, 'Player': player, 'Year': yr,
                       'Rows_Present': sz, 'Rows_Missing': 28 - sz})
    under_df = pd.DataFrame(under)

    # 5. Team name mapping table
    seen, map_rows = set(), []
    for raw, clean in TEAM_NAME_MAP.items():
        if clean not in seen:
            variants = sorted({k for k, v in TEAM_NAME_MAP.items() if v == clean})
            map_rows.append({'Canonical_Name': clean, 'Raw_Variants_Found': ' | '.join(variants)})
            seen.add(clean)
    teammap_df = pd.DataFrame(map_rows).sort_values('Canonical_Name')

    return {
        'full_dup': full_dup_df,
        'extra_dup': extra_dup_df,
        'corrupt': corrupt_df,
        'under': under_df,
        'teammap': teammap_df,
    }


def write_report(results: dict, output_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Summary'

    header_font = Font(bold=True, color='FFFFFF', name='Arial')
    header_fill = PatternFill('solid', start_color='2F5496')
    title_font = Font(bold=True, size=14, name='Arial')
    bold = Font(bold=True, name='Arial')
    normal = Font(name='Arial')

    summary_lines = [
        ("NBA Data Cleanup — Findings Summary", title_font),
        ("", normal),
        ("Correct baseline: 28 rows per player-year, not 29 or 30.", bold),
        ("Washington and Toronto never appear anywhere in the file, because the", normal),
        ("'State Option' column needs a real US state. So 28 teams is correct.", normal),
        ("", normal),
        (f"Full_Block_Duplicates: {len(results['full_dup'])} player-years", bold),
        (f"Single_Extra_Duplicates: {len(results['extra_dup'])} instances", bold),
        (f"Corrupted_Team_Column: {len(results['corrupt'])} player-years", bold),
        (f"Incomplete_Groups: {len(results['under'])} player-years", bold),
    ]
    for i, (text, font) in enumerate(summary_lines, start=1):
        ws.cell(row=i, column=1, value=text).font = font
    ws.column_dimensions['A'].width = 90

    def write_df(sheet, dframe):
        for j, col in enumerate(dframe.columns, start=1):
            c = sheet.cell(row=1, column=j, value=col)
            c.font = header_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal='center')
        for i, row in enumerate(dframe.itertuples(index=False), start=2):
            for j, val in enumerate(row, start=1):
                sheet.cell(row=i, column=j, value=val).font = normal
        for j, col in enumerate(dframe.columns, start=1):
            maxlen = max([len(str(col))] + [len(str(v)) for v in dframe[col].astype(str)])
            sheet.column_dimensions[get_column_letter(j)].width = min(max(maxlen + 2, 12), 60)
        sheet.freeze_panes = 'A2'

    write_df(wb.create_sheet('Full_Block_Duplicates'), results['full_dup'])
    write_df(wb.create_sheet('Single_Extra_Duplicates'), results['extra_dup'])
    write_df(wb.create_sheet('Corrupted_Team_Column'), results['corrupt'])
    write_df(wb.create_sheet('Incomplete_Groups'), results['under'])
    write_df(wb.create_sheet('Team_Name_Mapping'), results['teammap'])

    wb.save(output_path)
    print(f"Saved findings report to: {output_path}")


if __name__ == '__main__':
    if len(sys.argv) != 3:
        print("Usage: python generate_findings_report.py <input.xlsx> <findings_report.xlsx>")
        sys.exit(1)
    results = build_findings(sys.argv[1])
    write_report(results, sys.argv[2])
