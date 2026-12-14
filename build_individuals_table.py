"""
build_individuals_table.py
Part of: fieldemon
Builds an 'Individuals' sheet in the ringing data workbook.
Each row = one unique ringed bird, with full history derived from Ringing data.

Usage:
    Save exactly one .xlsx source workbook in input/, then run:
        py build_individuals_table.py
    The output is saved to output/ with a timestamp.
"""

import datetime
import collections
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Locate input/output folders ───────────────────────────────────────────────
PROJECT_DIR = Path(__file__).resolve().parent
INPUT_DIR   = PROJECT_DIR / 'input'
OUTPUT_DIR  = PROJECT_DIR / 'output'

source_workbooks = sorted(
    path for path in INPUT_DIR.glob('*.xlsx') if not path.name.startswith('~$')
)

if len(source_workbooks) != 1:
    raise RuntimeError(
        f'Expected exactly one .xlsx workbook in {INPUT_DIR}, '
        f'found {len(source_workbooks)}.'
    )

SRC = source_workbooks[0]
OUTPUT_DIR.mkdir(exist_ok=True)
OUT = OUTPUT_DIR / (
    f"Davidson_group_ringing_data_withIndividuals_"
    f"{datetime.datetime.now():%Y-%m-%d-%H-%M-%S}.xlsx"
)

# ── Constants ─────────────────────────────────────────────────────────────────
INCLUDED_SPECIES = {'BLUTI', 'GRETI'}
SKIP_SPECIES  = {'WINTER 2026 PLACEHOLDER', 'LOST', 'OVERLAPPED REMOVED', None}
SKIP_RINGTYPES = {'NOTRINGED', 'LOST', 'OVERLAPPED REMOVED', 'X', None}

# ── Load workbook ─────────────────────────────────────────────────────────────
wb = load_workbook(SRC)

for sheet_name in (
    'Individuals',
    'Summary',
    'nestlings_never_resited',
    'nestlings_never_resighted',
):
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]

ws_data = wb['Ringing data']
rows    = list(ws_data.iter_rows(values_only=True))
header  = rows[0]
data    = rows[1:]

def col(name):
    try:
        return header.index(name)
    except ValueError:
        raise ValueError(
            f'Column "{name}" not found in Ringing data sheet. '
            f'Available columns: {list(header)}'
        )

C_LOC      = col('location')
C_DATE     = col('date')
C_SPECIES  = col('species')
C_RINGNO   = col('ringNo')
C_RINGTYPE = col('ringType')
C_AGE      = col('age')
C_SEX      = col('sex')
C_SEXMTD   = col('sexingMethod')
C_WING     = col('wing')
C_WEIGHT   = col('weight')
C_TIME     = col('time')
C_INITIALS = col('initials')
C_PITTAG   = col('pittagNo')
C_COMMENT  = col('comment')
C_NESTBOX  = col('nestbox')
C_FEATHER  = col('featherLength')
C_BROOD    = col('broodSize')
C_LETTERID = col('nestlingLetterID')
C_UPLOAD   = col('NEEDS UPLOADING TO DEMON?')

# ── Helper functions ──────────────────────────────────────────────────────────
def parse_date(val, row_num):
    if val is None or val == '':
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, str):
        date_text = val.strip()
        try:
            parsed_date = datetime.date.fromisoformat(date_text)
            if parsed_date.isoformat() == date_text:
                return parsed_date
        except ValueError:
            pass
    raise ValueError(
        f'Invalid date in Ringing data row {row_num}: {val!r}. '
        'Expected YYYY-MM-DD.'
    )

def get_year(val):
    return val.year if val else None

def format_date(val):
    return val.isoformat() if val else ''

def is_age_one(value):
    return value == 1 or (isinstance(value, str) and value.strip() == '1')

def estimate_hatch_year(first_date, first_age):
    """
    Estimate hatch year from first seen date and age code.
    Returns (hatch_year, is_exact).
    Age codes: 1=pullus, 3=current year, 4=before current year,
    5=previous year, 6=before previous year.
    """
    if not first_date or first_age is None:
        return None, False
    year = get_year(first_date)
    if year is None:
        return None, False
    try:
        age = int(str(first_age)[0])
    except (ValueError, TypeError):
        return None, False

    if age == 1:
        return year, True    # pullus — hatched this year, exact
    elif age == 3:
        return year, True    # first year — hatched this year, exact
    elif age == 4:
        return f'before {year}', False
    elif age == 5:
        return year - 1, True
    elif age == 6:
        return f'before {year - 1}', False
    else:
        return None, False

# ── Build individuals dictionary ──────────────────────────────────────────────
individuals   = {}   # ring_no → dict
ring_record_counts = collections.Counter()
nestbox_age_one_ring_numbers = set()
hatched_nestboxes = {}
annual_ringed = collections.defaultdict(set)
annual_nestbox_nestlings = collections.defaultdict(set)
seasonal_recorded = collections.defaultdict(set)
seasonal_target_hatch_years = collections.defaultdict(set)
age_one_nestbox_by_species_year = collections.defaultdict(set)
nestling_link = {}   # (nestbox, letterID, year) → ring_no
ambiguous_links = set()  # (nestbox, letterID, year) with >1 ring
nestling_link_records = collections.defaultdict(dict)

for i, row in enumerate(data):
    row_num  = i + 2  # 1-based index + header row
    species  = row[C_SPECIES]
    if species not in INCLUDED_SPECIES:
        continue

    ringno   = row[C_RINGNO]
    nestbox  = row[C_NESTBOX]
    has_nestbox = bool(nestbox and str(nestbox).strip())
    if ringno:
        ring_record_counts[ringno] += 1
        age = row[C_AGE]
        if is_age_one(age) and has_nestbox:
            nestbox_age_one_ring_numbers.add(ringno)
            hatched_nestboxes.setdefault(ringno, nestbox)
            if ringno in individuals and not individuals[ringno]['hatched_nestbox']:
                individuals[ringno]['hatched_nestbox'] = nestbox

    ringtype = row[C_RINGTYPE]
    ringtype_code = str(ringtype).strip() if ringtype is not None else ''
    date     = parse_date(row[C_DATE], row_num)
    letterid = row[C_LETTERID]
    year     = get_year(date)

    if ringno and date:
        year_species = (date.year, species)
        if ringtype_code == 'N':
            annual_ringed[year_species].add(ringno)
            if is_age_one(row[C_AGE]) and has_nestbox:
                annual_nestbox_nestlings[year_species].add(ringno)

        if ringtype_code in ('N', 'R'):
            if date.month >= 7 or date.month <= 3:
                seasonal_recorded[year_species].add(ringno)
                target_hatch_year = date.year if date.month >= 7 else date.year - 1
                seasonal_target_hatch_years[
                    (date.year, species, ringno)
                ].add(target_hatch_year)

        if date.month in (4, 5, 6) and is_age_one(row[C_AGE]) and has_nestbox:
            age_one_nestbox_by_species_year[(species, date.year)].add(ringno)

    # Skip placeholder and invalid rows
    if species in SKIP_SPECIES:
        continue
    if not ringno:
        continue
    if str(ringtype) in SKIP_RINGTYPES:
        continue

    if ringno not in individuals:
        hatch_year, hatch_exact = estimate_hatch_year(date, row[C_AGE])
        individuals[ringno] = {
            'ring_no':          ringno,
            'species':          species,
            'sex':              row[C_SEX] if row[C_SEXMTD] != 'G' else '',
            'first_seen':       date,
            'last_seen':        date,
            'first_ringtype':   ringtype,
            'first_age':        row[C_AGE],
            'hatch_year':       hatch_year,
            'hatch_exact':      hatch_exact,
            'first_location':   row[C_LOC],
            'hatched_nestbox':  hatched_nestboxes.get(ringno, ''),
            'nestling_letter':  letterid,
            'pit_tag':          row[C_PITTAG],
            'n_records':        1,
            'sex_conflict':     False,
            'species_conflict': False,
            'first_row':        row_num,
            'conflict_rows':    [],
            'ambiguous_link':   False,
        }
    else:
        ind = individuals[ringno]
        ind['n_records'] += 1

        # Update last seen date
        if date and (ind['last_seen'] is None or date > ind['last_seen']):
            ind['last_seen'] = date

        # Sex conflict (ignore G sexing method — that is provisional only)
        if row[C_SEXMTD] != 'G' and row[C_SEX] and ind['sex']:
            if row[C_SEX] != ind['sex']:
                ind['sex_conflict'] = True
                ind['conflict_rows'].append(
                    f'Sex conflict row {row_num} '
                    f'(recorded {row[C_SEX]}, expected {ind["sex"]})'
                )

        # Species conflict
        if species != ind['species']:
            ind['species_conflict'] = True
            ind['conflict_rows'].append(
                f'Species conflict row {row_num}: '
                f'{ind["species"]} vs {species}'
            )

        # Pick up pit tag if not already recorded
        if row[C_PITTAG] and not ind['pit_tag']:
            ind['pit_tag'] = row[C_PITTAG]

        # Pick up nestling letter if not already recorded
        if letterid and not ind['nestling_letter']:
            ind['nestling_letter'] = letterid

    # Build nestling link lookup for future pre-ringing rows
    if letterid and nestbox and year:
        key = (nestbox, letterid, year)
        nestling_link_records[key].setdefault(ringno, {
            'row_num': row_num,
            'species': species,
            'date': date,
        })
        if key in nestling_link:
            if nestling_link[key] != ringno:
                ambiguous_links.add(key)
                individuals[ringno]['ambiguous_link'] = True
                if nestling_link[key] in individuals:
                    individuals[nestling_link[key]]['ambiguous_link'] = True
        else:
            nestling_link[key] = ringno

seasonal_hatch_nestlings = collections.defaultdict(set)
for (year, species, ringno), target_hatch_years in seasonal_target_hatch_years.items():
    if any(
        ringno in age_one_nestbox_by_species_year[(species, target_year)]
        for target_year in target_hatch_years
    ):
        seasonal_hatch_nestlings[(year, species)].add(ringno)

summary_years = {
    year
    for year, species in set(annual_ringed) | set(seasonal_recorded)
}
summary_rows = []
for year in sorted(summary_years):
    for species in sorted(INCLUDED_SPECIES):
        key = (year, species)
        ringed = annual_ringed[key]
        nestbox_nestlings = annual_nestbox_nestlings[key]
        resighted_nestlings = {
            ringno for ringno in nestbox_nestlings
            if ring_record_counts[ringno] >= 2
        }
        seasonal_birds = seasonal_recorded[key]
        seasonal_hatchlings = seasonal_hatch_nestlings[key]
        summary_rows.append((
            year,
            species,
            len(ringed),
            len(nestbox_nestlings),
            len(resighted_nestlings),
            len(resighted_nestlings) / len(nestbox_nestlings)
            if nestbox_nestlings else None,
            len(seasonal_birds),
            len(seasonal_hatchlings),
            len(seasonal_hatchlings) / len(seasonal_birds)
            if seasonal_birds else None,
        ))

# ── Split never-resighted nestlings and sort both tables ──────────────────────
never_resighted_ring_numbers = {
    ringno for ringno in nestbox_age_one_ring_numbers
    if ring_record_counts[ringno] == 1
}
sorted_individuals = sorted(
    (ind for ind in individuals.values()
     if ind['ring_no'] not in never_resighted_ring_numbers),
    key=lambda x: (x['first_seen'] or datetime.date.min, x['ring_no'])
)
sorted_never_resighted = sorted(
    (ind for ind in individuals.values()
     if ind['ring_no'] in never_resighted_ring_numbers),
    key=lambda x: (x['first_seen'] or datetime.date.min, x['ring_no'])
)

# ── Styles ────────────────────────────────────────────────────────────────────
FONT_HEADER   = Font(name='Arial', bold=True, color='FFFFFF', size=10)
FONT_NORMAL   = Font(name='Arial', size=10)
FONT_CONFLICT = Font(name='Arial', size=10, color='CC0000')
FONT_NOTE     = Font(name='Arial', size=9, italic=True, color='666666')

FILL_HEADER   = PatternFill('solid', fgColor='1A5276')
FILL_ERROR_HEADER = PatternFill('solid', fgColor='8B0000')
FILL_CONFLICT = PatternFill('solid', fgColor='FADBD8')
FILL_AMBIG    = PatternFill('solid', fgColor='FEF9E7')

thin   = Side(style='thin', color='CCCCCC')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header(cell):
    cell.font      = FONT_HEADER
    cell.fill      = FILL_HEADER
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border    = BORDER

def style_cell(cell, conflict=False, ambig=False):
    cell.font      = FONT_CONFLICT if conflict else FONT_NORMAL
    cell.fill      = FILL_CONFLICT if conflict else (FILL_AMBIG if ambig else PatternFill())
    cell.alignment = Alignment(vertical='center')
    cell.border    = BORDER

# ── Build Errors tab ─────────────────────────────────────────────────────────
ERR_COLS = [
    'Ringing data\nrow number', 'Ring No', 'Species', 'Date', 'Issue type', 'Details',
]

if 'Errors' in wb.sheetnames:
    ws_err = wb['Errors']
    existing_headers = tuple(ws_err.cell(row=1, column=c).value for c in range(1, len(ERR_COLS) + 1))
    if existing_headers != tuple(ERR_COLS):
        raise ValueError('Existing Errors sheet has unexpected column headers.')
else:
    ws_err = wb.create_sheet('Errors')
    for c, header_text in enumerate(ERR_COLS, 1):
        cell = ws_err.cell(row=1, column=c, value=header_text)
        cell.font = FONT_HEADER
        cell.fill = FILL_ERROR_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER
    ws_err.row_dimensions[1].height = 35

for column, width in {'A': 16, 'B': 14, 'C': 12, 'D': 14, 'E': 30, 'F': 65}.items():
    ws_err.column_dimensions[column].width = width

if ws_err.max_row == 2 and ws_err.cell(row=2, column=1).value == 'No errors found':
    ws_err.delete_rows(2)

error_row = ws_err.max_row + 1
for key in sorted(ambiguous_links, key=lambda item: tuple(str(value) for value in item)):
    nestbox, letterid, year = key
    records = nestling_link_records[key]
    ring_numbers = sorted(records, key=str)
    details = (
        f'Nestbox {nestbox}, letter {letterid}, year {year} is linked to multiple '
        f'ring numbers: {", ".join(str(ring_no) for ring_no in ring_numbers)}.'
    )
    for ring_no in ring_numbers:
        record = records[ring_no]
        values = [
            record['row_num'], ring_no, record['species'], format_date(record['date']),
            'Ambiguous nestling link', details,
        ]
        for column, value in enumerate(values, 1):
            cell = ws_err.cell(row=error_row, column=column, value=value)
            style_cell(cell)
        error_row += 1

ws_err.freeze_panes = 'A2'
ws_err.auto_filter.ref = f'A1:F{max(ws_err.max_row, 1)}'

# ── Build Summary and Individuals sheets ─────────────────────────────────────
ws_summary = wb.create_sheet('Summary')
ws_ind = wb.create_sheet('Individuals')
ws_never_resighted = wb.create_sheet('nestlings_never_resighted')

IND_COLS = [
    'ring_no',
    'species',
    'sex',
    'first_seen',
    'last_seen',
    'n_records',
    'ring_type_first',
    'age_first_seen',
    'hatch_year',
    'hatch_year_exact',
    'first_location',
    'hatched_nestbox',
    'nestling_letter_id',
    'pit_tag',
    'sex_conflict',
    'species_conflict',
    'ambiguous_nestling_link',
    'conflict_details',
    'first_row_in_ringing_data',
]

COL_WIDTHS = {
    'ring_no': 12,
    'species': 10,
    'sex': 6,
    'first_seen': 13,
    'last_seen': 13,
    'n_records': 10,
    'ring_type_first': 10,
    'age_first_seen': 8,
    'hatch_year': 12,
    'hatch_year_exact': 16,
    'first_location': 20,
    'hatched_nestbox': 16,
    'nestling_letter_id': 16,
    'pit_tag': 16,
    'sex_conflict': 12,
    'species_conflict': 14,
    'ambiguous_nestling_link': 24,
    'conflict_details': 55,
    'first_row_in_ringing_data': 24,
}

SUMMARY_COLS = [
    'year',
    'species',
    'unique_birds_ringed',
    'nestbox_nestlings_ringed',
    'nestbox_nestlings_resighted',
    'proportion_nestbox_nestlings_resighted',
    'unique_birds_recorded_july_march',
    'birds_with_age1_nestbox_record_in_previous_hatch_period',
    'proportion_with_age1_nestbox_record_in_previous_hatch_period',
]
SUMMARY_WIDTHS = {
    'year': 10,
    'species': 12,
    'unique_birds_ringed': 20,
    'nestbox_nestlings_ringed': 25,
    'nestbox_nestlings_resighted': 27,
    'proportion_nestbox_nestlings_resighted': 40,
    'unique_birds_recorded_july_march': 34,
    'birds_with_age1_nestbox_record_in_previous_hatch_period': 54,
    'proportion_with_age1_nestbox_record_in_previous_hatch_period': 60,
}

for c, h in enumerate(SUMMARY_COLS, 1):
    cell = ws_summary.cell(row=1, column=c, value=h)
    style_header(cell)
    ws_summary.column_dimensions[get_column_letter(c)].width = SUMMARY_WIDTHS[h]

for r_idx, values in enumerate(summary_rows, 2):
    for c_idx, value in enumerate(values, 1):
        cell = ws_summary.cell(row=r_idx, column=c_idx, value=value)
        style_cell(cell)
    ws_summary.cell(row=r_idx, column=6).number_format = '0.0%'
    ws_summary.cell(row=r_idx, column=9).number_format = '0.0%'

ws_summary.row_dimensions[1].height = 35
ws_summary.freeze_panes = 'A2'
ws_summary.auto_filter.ref = (
    f'A1:{get_column_letter(len(SUMMARY_COLS))}{max(1, len(summary_rows) + 1)}'
)

for worksheet, records in (
    (ws_ind, sorted_individuals),
    (ws_never_resighted, sorted_never_resighted),
):
    for c, h in enumerate(IND_COLS, 1):
        cell = worksheet.cell(row=1, column=c, value=h)
        style_header(cell)
        worksheet.column_dimensions[get_column_letter(c)].width = COL_WIDTHS.get(h, 14)

    worksheet.row_dimensions[1].height = 35

    for r_idx, ind in enumerate(records, 2):
        conflict = ind['sex_conflict'] or ind['species_conflict']
        ambig    = ind['ambiguous_link']

        values = [
            ind['ring_no'],
            ind['species'],
            ind['sex'] or '',
            format_date(ind['first_seen']),
            format_date(ind['last_seen']),
            ind['n_records'],
            ind['first_ringtype'],
            ind['first_age'],
            ind['hatch_year'],
            'yes' if ind['hatch_exact'] else 'no',
            ind['first_location'],
            ind['hatched_nestbox'] or '',
            ind['nestling_letter'] or '',
            ind['pit_tag'] or '',
            'YES' if ind['sex_conflict'] else '',
            'YES' if ind['species_conflict'] else '',
            'YES' if ambig else '',
            '; '.join(ind['conflict_rows']) if ind['conflict_rows'] else '',
            ind['first_row'],
        ]

        for c_idx, val in enumerate(values, 1):
            cell = worksheet.cell(row=r_idx, column=c_idx, value=val)
            style_cell(cell, conflict=conflict, ambig=ambig)

    worksheet.freeze_panes = 'A2'
    worksheet.auto_filter.ref = f'A1:{get_column_letter(len(IND_COLS))}1'

    # ── Summary note ──────────────────────────────────────────────────────────
    note_row = len(records) + 3
    note = worksheet.cell(
        row=note_row, column=1,
        value=(
            f'Generated {datetime.datetime.now().strftime("%Y-%m-%d %H:%M")} '
            f'from {len(data)} rows in {SRC.name}. '
            f'{len(records)} unique ringed birds. '
            f'Red rows = sex or species conflict. '
            f'Yellow rows = ambiguous nestling letter ID link '
            f'(same nestbox + letter + year on more than one ring number). '
            f'Regenerate by running build_individuals_table.py.'
        )
    )
    note.font = FONT_NOTE
    worksheet.merge_cells(
        start_row=note_row, start_column=1,
        end_row=note_row,   end_column=len(IND_COLS)
    )

# ── Save ──────────────────────────────────────────────────────────────────────
wb.save(OUT)

# ── Console report ────────────────────────────────────────────────────────────
conflicts = [i for i in sorted_individuals if i['sex_conflict'] or i['species_conflict']]
ambiguous = [i for i in sorted_individuals if i['ambiguous_link']]

print(f'Source:           {SRC.name}')
print(f'Output:           {OUT.name}')
print(f'Unique birds:     {len(sorted_individuals)}')
print(f'Conflicts:        {len(conflicts)}')
print(f'Ambiguous links:  {len(ambiguous)}')

if conflicts:
    print('\nConflicts to review:')
    for ind in conflicts:
        print(f'  {ind["ring_no"]} ({ind["species"]}), '
              f'first row {ind["first_row"]}: '
              f'{"; ".join(ind["conflict_rows"])}')

if ambiguous:
    print('\nAmbiguous nestling links:')
    for ind in ambiguous:
        print(f'  {ind["ring_no"]} ({ind["species"]}), '
              f'nestbox {ind["hatched_nestbox"]}, '
              f'letter {ind["nestling_letter"]}')
