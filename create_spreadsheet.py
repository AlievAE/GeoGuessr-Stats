import argparse
import json
import pandas as pd
import pycountry
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule


def get_country_name(code):
    """Convert country code to full name."""
    try:
        return pycountry.countries.get(alpha_2=code).name
    except:
        return code


def get_region(code):
    """Map country code to region."""
    if not code:
        return ""
    
    # Define regions as a dictionary with priority order
    # Regions are checked in order, so more specific regions should come first
    regions = {
        'CIS': {'RU', 'BY', 'KZ', 'AM', 'AZ', 'MD', 'KG', 'TJ', 'UZ', 'TM'},
        'Middle East': {'AE', 'BH', 'CY', 'EG', 'IR', 'IQ', 'IL', 'JO', 'KW', 'LB', 'OM', 
                        'PS', 'QA', 'SA', 'SY', 'TR', 'YE'},
        'Western Europe': {'AT', 'BE', 'CH', 'DE', 'FR', 'IE', 'LI', 'LU', 'MC', 'NL', 'AD'},
        'Eastern Europe': {'AL', 'BA', 'BG', 'BY', 'CZ', 'EE', 'HR', 'HU', 'LT', 'LV', 'MD', 
                           'ME', 'MK', 'PL', 'RO', 'RS', 'SI', 'SK', 'UA', 'XK'},
        'Northern Europe': {'DK', 'FI', 'IS', 'NO', 'SE', 'GB', 'FO', 'GG', 'JE', 'AX', 'GL'},
        'Southern Europe': {'ES', 'IT', 'PT', 'GR', 'CY', 'MT', 'SM', 'VA'},
        'Asia': {'AF', 'AM', 'AZ', 'BD', 'BH', 'BN', 'BT', 'CN', 'GE', 'HK', 'ID', 'IN', 'IR', 
                 'IQ', 'IL', 'JP', 'JO', 'KZ', 'KW', 'KG', 'LA', 'LB', 'MO', 'MY', 'MV', 'MN', 
                 'MM', 'NP', 'KP', 'OM', 'PK', 'PS', 'PH', 'QA', 'SA', 'SG', 'KR', 'LK', 'SY', 
                 'TW', 'TJ', 'TH', 'TL', 'TR', 'AE', 'UZ', 'VN', 'YE'},
        'Central America': {'BZ', 'CR', 'SV', 'GT', 'HN', 'NI', 'PA', 'MX'},
        'North America': {'CA', 'US', 'PM', 'BM', 'KY', 'CU', 'JM', 'HT', 'DO', 
                          'PR', 'BS', 'BB', 'AG', 'DM', 'GD', 'KN', 'LC', 'VC', 'TT'},
        'South America': {'AR', 'BO', 'BR', 'CL', 'CO', 'EC', 'FK', 'GF', 'GY', 'PY', 'PE', 
                          'SR', 'UY', 'VE'},
        'Africa': {'DZ', 'AO', 'BJ', 'BW', 'BF', 'BI', 'CV', 'CM', 'CF', 'TD', 'KM', 'CG', 
                   'CD', 'CI', 'DJ', 'EG', 'GQ', 'ER', 'SZ', 'ET', 'GA', 'GM', 'GH', 'GN', 
                   'GW', 'KE', 'LS', 'LR', 'LY', 'MG', 'MW', 'ML', 'MR', 'MU', 'YT', 'MA', 
                   'MZ', 'NA', 'NE', 'NG', 'RE', 'RW', 'SH', 'ST', 'SN', 'SC', 'SL', 'SO', 
                   'ZA', 'SS', 'SD', 'TZ', 'TG', 'TN', 'UG', 'EH', 'ZM', 'ZW'},
        'Oceania': {'AU', 'FJ', 'NC', 'NZ', 'PG', 'SB', 'VU', 'WS', 'TO', 'TV', 'KI', 'FM', 
                    'MH', 'NR', 'PW', 'AS', 'GU', 'MP', 'PF', 'CK', 'NU', 'PN', 'TK'},
    }
    
    # Traverse the dictionary to find the region
    for region, countries in regions.items():
        if code in countries:
            return region
    
    return 'Other'


def create_spreadsheet(input_file='results.json', output_file='daily_challenges_stats.xlsx'):
    """Create an Excel spreadsheet with GeoGuessr stats using formulas for auto-calculation."""
    
    # Load results
    with open(input_file, 'r') as f:
        data = json.load(f)
    
    wb = Workbook()
    
    # ========== CHALLENGES SHEET (Main Data Entry) ==========
    ws_challenges = wb.active
    ws_challenges.title = 'Challenges'
    
    # Headers with empty columns between rounds
    headers = ['Date', 'Total Score', '']  # Empty column after Total Score
    for i in range(1, 6):
        headers.extend([f'R{i} Country', f'R{i} Region', f'R{i} Score', f'R{i} Time'])
        if i < 5:  # Add empty column after each round except the last
            headers.append('')  # Empty column for spacing
    
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font = Font(bold=True, color='FFFFFF')
    
    for col, header in enumerate(headers, 1):
        cell = ws_challenges.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center')
    
    # Data rows with formula for Total Score (with empty columns between rounds)
    sorted_data = sorted(data, key=lambda x: x['date'], reverse=True)
    score_col_letters = []  # Track all score column letters for formatting
    
    # Column mapping: Date=1, Total=2, Empty=3, then for each round: Country, Region, Score, Time, [Empty]
    # R1: cols 4-7, empty=8
    # R2: cols 9-12, empty=13
    # R3: cols 14-17, empty=18
    # R4: cols 19-22, empty=23
    # R5: cols 24-27
    
    row_idx = 2
    for challenge in sorted_data:
        # Convert date string to date object
        date_str = challenge['date']
        date_obj = datetime.strptime(date_str, '%Y-%m-%d').date()
        date_cell = ws_challenges.cell(row=row_idx, column=1, value=date_obj)
        date_cell.number_format = 'YYYY-MM-DD'  # Set date format
        
        score_cols = []
        base_col = 4  # Rounds start at column 4 (after Date, Total Score, and empty column)
        for i, round_data in enumerate(challenge['rounds'], 1):
            country_code = round_data['countryCode']
            col = base_col + (i - 1) * 5  # Each round takes 5 columns (4 data + 1 empty)
            
            ws_challenges.cell(row=row_idx, column=col, value=country_code)
            ws_challenges.cell(row=row_idx, column=col + 1, value=get_region(country_code))
            score_col_letter = get_column_letter(col + 2)
            ws_challenges.cell(row=row_idx, column=col + 2, value=round_data['score'])
            score_cols.append(score_col_letter)
            if score_col_letter not in score_col_letters:
                score_col_letters.append(score_col_letter)
            ws_challenges.cell(row=row_idx, column=col + 3, value=round_data['time'])
            # Empty column is at col + 4 (handled by spacing)
        
        # Total Score formula (sum of all R*Score columns) - placed in column 2
        score_refs = ','.join([f'{c}{row_idx}' for c in score_cols])
        ws_challenges.cell(row=row_idx, column=2, value=f'=SUM({score_refs})')
        row_idx += 1
    
    # Add many empty rows for manual data entry (extend to row 10000)
    empty_rows_count = 10000
    last_data_row = len(sorted_data) + 1
    last_row_with_formatting = max(last_data_row, empty_rows_count)
    
    # Copy Total Score formula to empty rows (formula references current row's scores)
    for empty_row in range(last_data_row + 1, last_row_with_formatting + 1):
        # Copy Total Score formula pattern to each row (will reference that row's scores)
        score_cols_for_row = ['F', 'K', 'P', 'U', 'Z']  # Updated after adding empty column
        score_refs_for_row = ','.join([f'{c}{empty_row}' for c in score_cols_for_row])
        ws_challenges.cell(row=empty_row, column=2, value=f'=SUM({score_refs_for_row})')  # Total Score is now in column 2
    
    # Apply color scale formatting to score columns (red to green gradient)
    # Red (low scores) -> Yellow (medium) -> Green (high scores)
    for score_col in score_col_letters:
        # Main gradient: 0 (red) -> 4000 (yellow) -> 5000 (green)
        color_scale = ColorScaleRule(
            start_type='num', start_value=0, start_color='FF6B6B',  # Red
            mid_type='num', mid_value=4000, mid_color='FFD93D',  # Yellow at 4000
            end_type='num', end_value=5000, end_color='4CAF50'  # Green at 5000
        )
        ws_challenges.conditional_formatting.add(f'{score_col}2:{score_col}{last_row_with_formatting}', color_scale)
        
        # Special formatting for perfect scores (5000) - gold background with bold text
        perfect_fill = PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid')  # Gold
        perfect_font = Font(bold=True, color='000000', size=11)
        perfect_rule = CellIsRule(operator='equal', formula=[5000], fill=perfect_fill, font=perfect_font)
        ws_challenges.conditional_formatting.add(f'{score_col}2:{score_col}{last_row_with_formatting}', perfect_rule)
    
    # Also apply gradient to Total Score column (0 to 25000)
    total_score_col = 'B'  # Total Score is now in column 2
    total_color_scale = ColorScaleRule(
        start_type='num', start_value=0, start_color='FF6B6B',  # Red
        mid_type='num', mid_value=20000, mid_color='FFD93D',  # Yellow at 20000 (4000*5)
        end_type='num', end_value=25000, end_color='4CAF50'  # Green at 25000 (5000*5)
    )
    ws_challenges.conditional_formatting.add(f'{total_score_col}2:{total_score_col}{last_row_with_formatting}', total_color_scale)
    
    # Special formatting for perfect total scores (25000) - gold background
    perfect_total_fill = PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid')  # Gold
    perfect_total_font = Font(bold=True, color='000000', size=11)
    perfect_total_rule = CellIsRule(operator='equal', formula=[25000], fill=perfect_total_fill, font=perfect_total_font)
    ws_challenges.conditional_formatting.add(f'{total_score_col}2:{total_score_col}{last_row_with_formatting}', perfect_total_rule)
    
    # Add vertical borders to separate rounds and sections (extend to all empty rows)
    # Border style: thick black line
    border_side = Side(style='thick', color='000000')
    right_border = Border(right=border_side)
    
    # Columns that need right border: Date (1), Total (2), Empty (3), after each round (7, 12, 17, 22, 27), empty columns (8, 13, 18, 23)
    border_columns = [1, 2, 3, 7, 8, 12, 13, 17, 18, 22, 23, 27]
    
    for col_num in border_columns:
        col_letter = get_column_letter(col_num)
        for row in range(1, last_row_with_formatting + 1):
            cell = ws_challenges[f'{col_letter}{row}']
            # Preserve existing borders and add/update right border
            existing_border = cell.border or Border()
            new_border = Border(
                left=existing_border.left,
                right=border_side,
                top=existing_border.top,
                bottom=existing_border.bottom
            )
            cell.border = new_border
    
    # ========== OVERVIEW SHEET (Formulas) ==========
    ws_overview = wb.create_sheet('Overview')
    
    # Add date filter cells at the top
    ws_overview.cell(row=1, column=1, value='Start Date:').font = Font(bold=True)
    ws_overview.cell(row=1, column=2, value='').font = Font(bold=True)  # Empty cell for date input
    ws_overview.cell(row=1, column=3, value='End Date:').font = Font(bold=True)
    ws_overview.cell(row=1, column=4, value='').font = Font(bold=True)  # Empty cell for date input
    ws_overview.cell(row=1, column=5, value='(Leave empty to include all dates)').font = Font(italic=True, size=9)
    
    # Set default dates (can be edited by user)
    # Add visual highlighting to date input cells
    date_input_fill = PatternFill(start_color='FFFACD', end_color='FFFACD', fill_type='solid')  # Light yellow
    ws_overview.cell(row=1, column=2, value='').number_format = 'YYYY-MM-DD'  # Start date - user can enter
    ws_overview.cell(row=1, column=2).fill = date_input_fill
    ws_overview.cell(row=1, column=4, value='').number_format = 'YYYY-MM-DD'  # End date - user can enter
    ws_overview.cell(row=1, column=4).fill = date_input_fill
    
    # Date filter references (absolute to prevent breaking when sorting)
    start_date_ref = '$B$1'
    end_date_ref = '$D$1'
    date_col = 'A'  # Date column in Challenges sheet
    has_date_filter = f'OR(NOT(ISBLANK({start_date_ref})),NOT(ISBLANK({end_date_ref})))'
    start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
    end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
    
    # Score columns: F, K, P, U, Z (R1-R5 scores with empty columns between) - shifted after adding empty column
    score_cols = ['F', 'K', 'P', 'U', 'Z']
    total_score_col = 'B'  # Total Score column (column 2)
    
    # Build formulas with date filtering
    # Total Challenges - count dates within range
    total_challenges_no_date = f'COUNTA(Challenges!{date_col}2:{date_col}{last_row_with_formatting})'
    total_challenges_with_date = f'COUNTIFS(Challenges!{date_col}2:{date_col}{last_row_with_formatting},">="&{start_val},Challenges!{date_col}2:{date_col}{last_row_with_formatting},"<="&{end_val})'
    total_challenges_formula = f'IF({has_date_filter},{total_challenges_with_date},{total_challenges_no_date})'
    
    # Total Rounds - multiply challenges by 5
    total_rounds_formula = f'{total_challenges_formula}*5'
    
    # Average Challenge Score - with date filtering, exclude zeros
    avg_challenge_no_date = f'AVERAGEIF(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},">0",Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting})'
    avg_challenge_with_date = f'AVERAGEIFS(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},Challenges!{date_col}2:{date_col}{last_row_with_formatting},">="&{start_val},Challenges!{date_col}2:{date_col}{last_row_with_formatting},"<="&{end_val},Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},">0")'
    avg_challenge_formula = f'IFERROR(ROUND(IF({has_date_filter},{avg_challenge_with_date},{avg_challenge_no_date}),1),0)'
    
    # Best Challenge Score - with date filtering
    best_score_no_date = f'MAX(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting})'
    best_score_with_date = f'MAXIFS(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},Challenges!{date_col}2:{date_col}{last_row_with_formatting},">="&{start_val},Challenges!{date_col}2:{date_col}{last_row_with_formatting},"<="&{end_val})'
    best_score_formula = f'IF({has_date_filter},{best_score_with_date},{best_score_no_date})'
    
    # Worst Challenge Score - with date filtering, exclude zeros
    worst_score_no_date = f'IF(COUNTIF(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},">0")=0,0,MINIFS(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},">0"))'
    worst_score_with_date = f'IF(COUNTIFS(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},">0",Challenges!{date_col}2:{date_col}{last_row_with_formatting},">="&{start_val},Challenges!{date_col}2:{date_col}{last_row_with_formatting},"<="&{end_val})=0,0,MINIFS(Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},Challenges!{date_col}2:{date_col}{last_row_with_formatting},">="&{start_val},Challenges!{date_col}2:{date_col}{last_row_with_formatting},"<="&{end_val},Challenges!{total_score_col}2:{total_score_col}{last_row_with_formatting},">0"))'
    worst_score_formula = f'IF({has_date_filter},{worst_score_with_date},{worst_score_no_date})'
    
    # Perfect Rounds - with date filtering
    perfect_no_date = '+'.join([f'COUNTIF(Challenges!{c}2:{c}{last_row_with_formatting},5000)' for c in score_cols])
    perfect_with_date = '+'.join([f'COUNTIFS(Challenges!{c}2:{c}{last_row_with_formatting},5000,Challenges!{date_col}2:{date_col}{last_row_with_formatting},">="&{start_val},Challenges!{date_col}2:{date_col}{last_row_with_formatting},"<="&{end_val})' for c in score_cols])
    perfect_rounds_formula = f'IF({has_date_filter},{perfect_with_date},{perfect_no_date})'
    
    metrics = [
        ('Total Challenges', f'={total_challenges_formula}'),
        ('Total Rounds', f'={total_rounds_formula}'),
        ('Average Challenge Score', f'={avg_challenge_formula}'),
        ('Best Challenge Score', f'={best_score_formula}'),
        ('Worst Challenge Score', f'={worst_score_formula}'),
        ('Perfect Rounds (5000)', f'={perfect_rounds_formula}'),
    ]
    
    ws_overview.cell(row=2, column=1, value='Metric').font = Font(bold=True)
    ws_overview.cell(row=2, column=2, value='Value').font = Font(bold=True)
    
    for row, (metric, formula) in enumerate(metrics, 3):  # Start from row 3 (row 1 has date filters, row 2 has headers)
        ws_overview.cell(row=row, column=1, value=metric)
        ws_overview.cell(row=row, column=2, value=formula)
    
    # Apply color gradients to score-related metrics
    last_overview_row = len(metrics) + 2
    # For challenge scores (0-25000 range)
    challenge_score_color_scale = ColorScaleRule(
        start_type='num', start_value=0, start_color='FF6B6B',  # Red
        mid_type='num', mid_value=20000, mid_color='FFD93D',  # Yellow at 20000 (4000*5)
        end_type='num', end_value=25000, end_color='4CAF50'  # Green at 25000 (5000*5)
    )
    # Apply to Average, Best, Worst Challenge Score (rows 5, 6, 7)
    ws_overview.conditional_formatting.add(f'B5:B7', challenge_score_color_scale)
    
    # Special formatting for perfect challenge scores (25000) - gold background
    perfect_challenge_fill = PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid')  # Gold
    perfect_challenge_font = Font(bold=True, color='000000', size=11)
    perfect_challenge_rule = CellIsRule(operator='equal', formula=[25000], fill=perfect_challenge_fill, font=perfect_challenge_font)
    ws_overview.conditional_formatting.add(f'B5:B7', perfect_challenge_rule)
    
    # ========== COUNTRY STATS SHEET (Formulas) ==========
    ws_countries = wb.create_sheet('Country Stats')
    
    # Get unique countries from data
    all_countries = set()
    for challenge in data:
        for round_data in challenge['rounds']:
            if round_data['countryCode']:
                all_countries.add(round_data['countryCode'])
    
    # Add date filter cells at the top
    ws_countries.cell(row=1, column=1, value='Start Date:').font = Font(bold=True)
    ws_countries.cell(row=1, column=2, value='').font = Font(bold=True)  # Empty cell for date input
    ws_countries.cell(row=1, column=3, value='End Date:').font = Font(bold=True)
    ws_countries.cell(row=1, column=4, value='').font = Font(bold=True)  # Empty cell for date input
    ws_countries.cell(row=1, column=5, value='(Leave empty to include all dates)').font = Font(italic=True, size=9)
    
    # Set default dates (can be edited by user)
    # Add visual highlighting to date input cells
    date_input_fill = PatternFill(start_color='FFFACD', end_color='FFFACD', fill_type='solid')  # Light yellow
    ws_countries.cell(row=1, column=2, value='').number_format = 'YYYY-MM-DD'  # Start date - user can enter
    ws_countries.cell(row=1, column=2).fill = date_input_fill
    ws_countries.cell(row=1, column=4, value='').number_format = 'YYYY-MM-DD'  # End date - user can enter
    ws_countries.cell(row=1, column=4).fill = date_input_fill
    
    country_headers = ['Country Code', 'Country Name', 'Region', 'Rounds Played', 'Avg Score', 
                       'Median Score', 'Min Score', 'Max Score', 'Avg Time (s)']
    
    for col, header in enumerate(country_headers, 1):
        cell = ws_countries.cell(row=2, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
    
    # Country columns in Challenges: D, I, N, S, X (with empty columns between rounds) - shifted after adding empty column
    country_cols = ['D', 'I', 'N', 'S', 'X']
    score_cols = ['F', 'K', 'P', 'U', 'Z']  # Updated after adding empty column
    time_cols = ['G', 'L', 'Q', 'V', 'AA']  # Updated after adding empty column
    date_col = 'A'  # Date column in Challenges sheet
    
    # Date filter references (B1 = start date, D1 = end date) - absolute to prevent breaking when sorting
    start_date_ref = '$B$1'
    end_date_ref = '$D$1'
    
    for row, country_code in enumerate(sorted(all_countries), 3):  # Start from row 3 (row 1 has date filters, row 2 has headers)
        ws_countries.cell(row=row, column=1, value=country_code)
        ws_countries.cell(row=row, column=2, value=get_country_name(country_code))
        ws_countries.cell(row=row, column=3, value=get_region(country_code))
        
        # Build formulas: if both dates empty, use simple COUNTIF/SUMIF; otherwise use COUNTIFS/SUMIFS with dates
        # Check if dates are set
        has_date_filter = f'OR(NOT(ISBLANK({start_date_ref})),NOT(ISBLANK({end_date_ref})))'
        
        # Rounds Played
        countif_parts_no_date = [f'COUNTIF(Challenges!{c}2:{c}{last_row_with_formatting},$A{row})' for c in country_cols]
        countif_parts_with_date = []
        for c in country_cols:
            # COUNTIFS syntax: range1, criteria1, range2, criteria2, ...
            # When date is empty, use DATE(1900,1,1) or DATE(2100,12,31) - Excel will handle date comparison
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            countif_parts_with_date.append(f'COUNTIFS(Challenges!{c}2:{c}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})')
        countif_formula = f'IF({has_date_filter},{"+".join(countif_parts_with_date)},{"+".join(countif_parts_no_date)})'
        ws_countries.cell(row=row, column=4, value=f'={countif_formula}')
        
        # Avg Score
        sumif_parts_no_date = [f'SUMIF(Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},Challenges!{sc}2:{sc}{last_row_with_formatting})' for cc, sc in zip(country_cols, score_cols)]
        sumif_parts_with_date = []
        for cc, sc in zip(country_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            sumif_parts_with_date.append(f'SUMIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})')
        sumif_formula = f'IF({has_date_filter},{"+".join(sumif_parts_with_date)},{"+".join(sumif_parts_no_date)})'
        ws_countries.cell(row=row, column=5, value=f'=IF($D{row}=0,0,ROUND(({sumif_formula})/$D{row},1))')
        
        # Median Score - exclude empty cells
        # Build array of all scores, using TOCOL to handle empty arrays gracefully
        median_parts_no_date = []
        for cc, sc in zip(country_cols, score_cols):
            median_parts_no_date.append(f'FILTER(Challenges!{sc}2:{sc}{last_row_with_formatting},(Challenges!{cc}2:{cc}{last_row_with_formatting}=$A{row})*(Challenges!{sc}2:{sc}{last_row_with_formatting}<>""))')
        median_parts_with_date = []
        for cc, sc in zip(country_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            median_parts_with_date.append(f'FILTER(Challenges!{sc}2:{sc}{last_row_with_formatting},(Challenges!{cc}2:{cc}{last_row_with_formatting}=$A{row})*(Challenges!{sc}2:{sc}{last_row_with_formatting}<>"")*({date_range}>={start_val})*({date_range}<={end_val}))')
        # Combine arrays using TOCOL with ignore=3 (ignores errors and blanks) to handle empty arrays
        median_no_date = f'TOCOL(VSTACK({",".join(median_parts_no_date)}),3)'
        median_with_date = f'TOCOL(VSTACK({",".join(median_parts_with_date)}),3)'
        median_formula = f'IF($D{row}=0,0,IF({has_date_filter},IF(ROWS({median_with_date})=0,0,MEDIAN({median_with_date})),IF(ROWS({median_no_date})=0,0,MEDIAN({median_no_date}))))'
        ws_countries.cell(row=row, column=6, value=f'={median_formula}')
        
        # Min Score - exclude empty cells
        min_parts_no_date = []
        for cc, sc in zip(country_cols, score_cols):
            min_parts_no_date.append(f'IF(COUNTIFS(Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>")>0,MINIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>"),999999)')
        min_parts_with_date = []
        for cc, sc in zip(country_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            min_parts_with_date.append(f'IF(COUNTIFS(Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>")>0,MINIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>"),999999)')
        min_formula = f'IF({has_date_filter},MIN({",".join(min_parts_with_date)}),MIN({",".join(min_parts_no_date)}))'
        ws_countries.cell(row=row, column=7, value=f'=IF({min_formula}=999999,0,{min_formula})')
        
        # Max Score
        max_parts_no_date = []
        for cc, sc in zip(country_cols, score_cols):
            max_parts_no_date.append(f'IF(COUNTIF(Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row})>0,MAXIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row}),0)')
        max_parts_with_date = []
        for cc, sc in zip(country_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            max_parts_with_date.append(f'IF(COUNTIFS(Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})>0,MAXIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val}),0)')
        max_formula = f'IF({has_date_filter},MAX({",".join(max_parts_with_date)}),MAX({",".join(max_parts_no_date)}))'
        ws_countries.cell(row=row, column=8, value=f'={max_formula}')
        
        # Avg Time
        sumif_time_parts_no_date = [f'SUMIF(Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},Challenges!{tc}2:{tc}{last_row_with_formatting})' for cc, tc in zip(country_cols, time_cols)]
        sumif_time_parts_with_date = []
        for cc, tc in zip(country_cols, time_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            sumif_time_parts_with_date.append(f'SUMIFS(Challenges!{tc}2:{tc}{last_row_with_formatting},Challenges!{cc}2:{cc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})')
        sumif_time_formula = f'IF({has_date_filter},{"+".join(sumif_time_parts_with_date)},{"+".join(sumif_time_parts_no_date)})'
        ws_countries.cell(row=row, column=9, value=f'=IF($D{row}=0,0,ROUND(({sumif_time_formula})/$D{row},1))')
    
    # Apply color gradients to Country Stats score columns
    last_country_row = len(all_countries) + 2  # +2 because row 1 has date filters, row 2 has headers
    country_score_color_scale = ColorScaleRule(
        start_type='num', start_value=0, start_color='FF6B6B',  # Red
        mid_type='num', mid_value=4000, mid_color='FFD93D',  # Yellow at 4000
        end_type='num', end_value=5000, end_color='4CAF50'  # Green at 5000
    )
    ws_countries.conditional_formatting.add(f'E3:E{last_country_row}', country_score_color_scale)  # Avg Score (row 3+)
    ws_countries.conditional_formatting.add(f'F3:F{last_country_row}', country_score_color_scale)  # Median Score
    ws_countries.conditional_formatting.add(f'G3:G{last_country_row}', country_score_color_scale)  # Min Score
    ws_countries.conditional_formatting.add(f'H3:H{last_country_row}', country_score_color_scale)  # Max Score
    
    # Special formatting for perfect scores (5000) - gold background
    perfect_country_fill = PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid')  # Gold
    perfect_country_font = Font(bold=True, color='000000', size=11)
    perfect_country_rule = CellIsRule(operator='equal', formula=[5000], fill=perfect_country_fill, font=perfect_country_font)
    ws_countries.conditional_formatting.add(f'E3:H{last_country_row}', perfect_country_rule)
    
    # Add borders to Country Stats sheet (after Region, Rounds Played, and before Max Score)
    border_side = Side(style='thick', color='000000')
    country_border_cols = [3, 4, 8]  # After Region, Rounds Played, and before Max Score
    for col_num in country_border_cols:
        col_letter = get_column_letter(col_num)
        for row in range(1, last_country_row + 1):
            cell = ws_countries[f'{col_letter}{row}']
            existing_border = cell.border or Border()
            new_border = Border(
                left=existing_border.left,
                right=border_side,
                top=existing_border.top,
                bottom=existing_border.bottom
            )
            cell.border = new_border
    
    # ========== REGION STATS SHEET (Formulas) ==========
    ws_regions = wb.create_sheet('Region Stats')
    
    # Get unique regions from data
    all_regions = set()
    for challenge in data:
        for round_data in challenge['rounds']:
            if round_data['countryCode']:
                all_regions.add(get_region(round_data['countryCode']))
    
    # Add date filter cells at the top
    ws_regions.cell(row=1, column=1, value='Start Date:').font = Font(bold=True)
    ws_regions.cell(row=1, column=2, value='').font = Font(bold=True)  # Empty cell for date input
    ws_regions.cell(row=1, column=3, value='End Date:').font = Font(bold=True)
    ws_regions.cell(row=1, column=4, value='').font = Font(bold=True)  # Empty cell for date input
    ws_regions.cell(row=1, column=5, value='(Leave empty to include all dates)').font = Font(italic=True, size=9)
    
    # Set default dates (can be edited by user)
    # Add visual highlighting to date input cells
    date_input_fill = PatternFill(start_color='FFFACD', end_color='FFFACD', fill_type='solid')  # Light yellow
    ws_regions.cell(row=1, column=2, value='').number_format = 'YYYY-MM-DD'  # Start date - user can enter
    ws_regions.cell(row=1, column=2).fill = date_input_fill
    ws_regions.cell(row=1, column=4, value='').number_format = 'YYYY-MM-DD'  # End date - user can enter
    ws_regions.cell(row=1, column=4).fill = date_input_fill
    
    region_headers = ['Region', 'Rounds Played', 'Avg Score', 'Median Score', 'Min Score', 'Max Score', 'Avg Time (s)']
    
    for col, header in enumerate(region_headers, 1):
        cell = ws_regions.cell(row=2, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
    
    # Region columns in Challenges: E, J, O, T, Y (with empty columns between rounds) - shifted after adding empty column
    region_cols = ['E', 'J', 'O', 'T', 'Y']
    score_cols = ['F', 'K', 'P', 'U', 'Z']  # Score columns - same as Country Stats
    time_cols = ['G', 'L', 'Q', 'V', 'AA']  # Time columns - same as Country Stats
    date_col = 'A'  # Date column in Challenges sheet
    
    # Date filter references (B1 = start date, D1 = end date) - absolute to prevent breaking when sorting
    start_date_ref = '$B$1'
    end_date_ref = '$D$1'
    
    for row, region in enumerate(sorted([r for r in all_regions if r]), 3):  # Start from row 3
        ws_regions.cell(row=row, column=1, value=region)
        
        # Build formulas: if both dates empty, use simple COUNTIF/SUMIF; otherwise use COUNTIFS/SUMIFS with dates
        has_date_filter = f'OR(NOT(ISBLANK({start_date_ref})),NOT(ISBLANK({end_date_ref})))'
        
        # Rounds Played
        countif_parts_no_date = [f'COUNTIF(Challenges!{c}2:{c}{last_row_with_formatting},$A{row})' for c in region_cols]
        countif_parts_with_date = []
        for c in region_cols:
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            countif_parts_with_date.append(f'COUNTIFS(Challenges!{c}2:{c}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})')
        countif_formula = f'IF({has_date_filter},{"+".join(countif_parts_with_date)},{"+".join(countif_parts_no_date)})'
        ws_regions.cell(row=row, column=2, value=f'={countif_formula}')
        
        # Avg Score
        sumif_parts_no_date = [f'SUMIF(Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},Challenges!{sc}2:{sc}{last_row_with_formatting})' for rc, sc in zip(region_cols, score_cols)]
        sumif_parts_with_date = []
        for rc, sc in zip(region_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            sumif_parts_with_date.append(f'SUMIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})')
        sumif_formula = f'IF({has_date_filter},{"+".join(sumif_parts_with_date)},{"+".join(sumif_parts_no_date)})'
        ws_regions.cell(row=row, column=3, value=f'=IF($B{row}=0,0,ROUND(({sumif_formula})/$B{row},1))')
        
        # Median Score - exclude empty cells
        # Build array of all scores, using TOCOL to handle empty arrays gracefully
        median_parts_no_date = []
        for rc, sc in zip(region_cols, score_cols):
            median_parts_no_date.append(f'FILTER(Challenges!{sc}2:{sc}{last_row_with_formatting},(Challenges!{rc}2:{rc}{last_row_with_formatting}=$A{row})*(Challenges!{sc}2:{sc}{last_row_with_formatting}<>""))')
        median_parts_with_date = []
        for rc, sc in zip(region_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            median_parts_with_date.append(f'FILTER(Challenges!{sc}2:{sc}{last_row_with_formatting},(Challenges!{rc}2:{rc}{last_row_with_formatting}=$A{row})*(Challenges!{sc}2:{sc}{last_row_with_formatting}<>"")*({date_range}>={start_val})*({date_range}<={end_val}))')
        # Combine arrays using TOCOL with ignore=3 (ignores errors and blanks) to handle empty arrays
        median_no_date = f'TOCOL(VSTACK({",".join(median_parts_no_date)}),3)'
        median_with_date = f'TOCOL(VSTACK({",".join(median_parts_with_date)}),3)'
        median_formula = f'IF($B{row}=0,0,IF({has_date_filter},IF(ROWS({median_with_date})=0,0,MEDIAN({median_with_date})),IF(ROWS({median_no_date})=0,0,MEDIAN({median_no_date}))))'
        ws_regions.cell(row=row, column=4, value=f'={median_formula}')
        
        # Min Score - exclude empty cells
        min_parts_no_date = []
        for rc, sc in zip(region_cols, score_cols):
            min_parts_no_date.append(f'IF(COUNTIFS(Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>")>0,MINIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>"),999999)')
        min_parts_with_date = []
        for rc, sc in zip(region_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            min_parts_with_date.append(f'IF(COUNTIFS(Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>")>0,MINIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val},Challenges!{sc}2:{sc}{last_row_with_formatting},"<>"),999999)')
        min_formula = f'IF({has_date_filter},MIN({",".join(min_parts_with_date)}),MIN({",".join(min_parts_no_date)}))'
        ws_regions.cell(row=row, column=5, value=f'=IF({min_formula}=999999,0,{min_formula})')
        
        # Max Score
        max_parts_no_date = []
        for rc, sc in zip(region_cols, score_cols):
            max_parts_no_date.append(f'IF(COUNTIF(Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row})>0,MAXIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row}),0)')
        max_parts_with_date = []
        for rc, sc in zip(region_cols, score_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            max_parts_with_date.append(f'IF(COUNTIFS(Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})>0,MAXIFS(Challenges!{sc}2:{sc}{last_row_with_formatting},Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val}),0)')
        max_formula = f'IF({has_date_filter},MAX({",".join(max_parts_with_date)}),MAX({",".join(max_parts_no_date)}))'
        ws_regions.cell(row=row, column=6, value=f'={max_formula}')
        
        # Avg Time
        sumif_time_parts_no_date = [f'SUMIF(Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},Challenges!{tc}2:{tc}{last_row_with_formatting})' for rc, tc in zip(region_cols, time_cols)]
        sumif_time_parts_with_date = []
        for rc, tc in zip(region_cols, time_cols):
            date_range = f'Challenges!{date_col}2:{date_col}{last_row_with_formatting}'
            start_val = f'IF(ISBLANK({start_date_ref}),DATE(1900,1,1),{start_date_ref})'
            end_val = f'IF(ISBLANK({end_date_ref}),DATE(2100,12,31),{end_date_ref})'
            sumif_time_parts_with_date.append(f'SUMIFS(Challenges!{tc}2:{tc}{last_row_with_formatting},Challenges!{rc}2:{rc}{last_row_with_formatting},$A{row},{date_range},">="&{start_val},{date_range},"<="&{end_val})')
        sumif_time_formula = f'IF({has_date_filter},{"+".join(sumif_time_parts_with_date)},{"+".join(sumif_time_parts_no_date)})'
        ws_regions.cell(row=row, column=7, value=f'=IF($B{row}=0,0,ROUND(({sumif_time_formula})/$B{row},1))')
    
    # Apply color gradients to Region Stats score columns
    last_region_row = len([r for r in all_regions if r]) + 2  # +2 because row 1 has date filters, row 2 has headers
    region_score_color_scale = ColorScaleRule(
        start_type='num', start_value=0, start_color='FF6B6B',  # Red
        mid_type='num', mid_value=4000, mid_color='FFD93D',  # Yellow at 4000
        end_type='num', end_value=5000, end_color='4CAF50'  # Green at 5000
    )
    ws_regions.conditional_formatting.add(f'C3:C{last_region_row}', region_score_color_scale)  # Avg Score (row 3+)
    ws_regions.conditional_formatting.add(f'D3:D{last_region_row}', region_score_color_scale)  # Median Score
    ws_regions.conditional_formatting.add(f'E3:E{last_region_row}', region_score_color_scale)  # Min Score
    ws_regions.conditional_formatting.add(f'F3:F{last_region_row}', region_score_color_scale)  # Max Score
    
    # Special formatting for perfect scores (5000) - gold background
    perfect_region_fill = PatternFill(start_color='FFD700', end_color='FFD700', fill_type='solid')  # Gold
    perfect_region_font = Font(bold=True, color='000000', size=11)
    perfect_region_rule = CellIsRule(operator='equal', formula=[5000], fill=perfect_region_fill, font=perfect_region_font)
    ws_regions.conditional_formatting.add(f'C3:F{last_region_row}', perfect_region_rule)
    
    # Add borders to Region Stats sheet (after Rounds Played and before Max Score)
    region_border_cols = [2, 6]  # After Rounds Played, and before Max Score
    for col_num in region_border_cols:
        col_letter = get_column_letter(col_num)
        for row in range(1, last_region_row + 1):
            cell = ws_regions[f'{col_letter}{row}']
            existing_border = cell.border or Border()
            new_border = Border(
                left=existing_border.left,
                right=border_side,
                top=existing_border.top,
                bottom=existing_border.bottom
            )
            cell.border = new_border
    
    # ========== ADD AUTO-FILTER (SORTABLE COLUMNS) ==========
    # Challenges sheet: Headers in row 1, data from row 2 to last_row_with_formatting
    ws_challenges.auto_filter.ref = f'A1:Z{last_row_with_formatting}'
    
    # Country Stats sheet: Headers in row 2, data from row 3 to last_country_row
    ws_countries.auto_filter.ref = f'A2:I{last_country_row}'
    
    # Region Stats sheet: Headers in row 2, data from row 3 to last_region_row
    ws_regions.auto_filter.ref = f'A2:G{last_region_row}'
    
    # ========== AUTO-FIT COLUMNS ==========
    for ws in wb.worksheets:
        for column in ws.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            ws.column_dimensions[column_letter].width = min(max_length + 2, 20)
    
    # Make Country, Score, and Time columns wider in Challenges sheet
    # Country columns: D, I, N, S, X (shifted after adding empty column)
    country_cols_challenges = ['D', 'I', 'N', 'S', 'X']
    # Score columns: F, K, P, U, Z (shifted after adding empty column)
    score_cols_challenges = ['F', 'K', 'P', 'U', 'Z']
    # Time columns: G, L, Q, V, AA (shifted after adding empty column)
    time_cols_challenges = ['G', 'L', 'Q', 'V', 'AA']
    
    for col_letter in country_cols_challenges:
        ws_challenges.column_dimensions[col_letter].width = max(ws_challenges.column_dimensions[col_letter].width, 14)
    for col_letter in score_cols_challenges:
        ws_challenges.column_dimensions[col_letter].width = max(ws_challenges.column_dimensions[col_letter].width, 12)
    for col_letter in time_cols_challenges:
        ws_challenges.column_dimensions[col_letter].width = max(ws_challenges.column_dimensions[col_letter].width, 12)
    
    # Make column D wider in Overview sheet
    ws_overview.column_dimensions['D'].width = max(ws_overview.column_dimensions['D'].width, 14)
    
    wb.save(output_file)
    print(f"Spreadsheet saved to {output_file}")
    print(f"\nThe spreadsheet uses formulas - edit data in 'Challenges' sheet and stats will auto-update!")
    print(f"Total challenges: {len(data)}")


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Create GeoGuessr statistics spreadsheet')
    parser.add_argument('--input_file', '-i', default='results.json',
                       help='Input JSON file with challenge results (default: results.json)')
    parser.add_argument('--output_file', '-o', default='daily_challenges_stats.xlsx',
                       help='Output Excel file path (default: daily_challenges_stats.xlsx)')
    
    args = parser.parse_args()
    create_spreadsheet(input_file=args.input_file, output_file=args.output_file)
