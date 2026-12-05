import json
from decimal import Decimal, ROUND_CEILING, ROUND_FLOOR

TEXT = ['fips', 'stusps', 'state', 'state_name', 'hud_area_code', 'hud_area_name', 'county', 'County_Name', 'county_town_name']
SIZED = ['%s_%d' % (group, i) for group in ('l50', 'ELI', 'l80') for i in range(1, 9)]
FACTORS = ('0.70', '0.80', '0.90', '1.00', '1.08', '1.16', '1.24', '1.32')
FLOOR = Decimal('0.95')
MAX_FILE_BYTES = 32 * 1024 * 1024
MAX_PART_BYTES = 64 * 1024 * 1024
FIPS = r'[0-9]{10}'
WHOLE = r'[0-9]{1,9}'
MEDIAN = r'median([0-9]{4})'
CELL_REF = r'([A-Z]{1,3})([1-9][0-9]{0,6})'
SHARED_INDEX = r'[0-9]{1,9}'
SHEET_TARGET = r'(?:/xl/)?worksheets/(sheet[0-9]{1,4}\.xml)'
CAP_PERCENT = r'(?:0|[1-9][0-9]?)(?:\.[0-9]{1,4})?'

def show(text):
    return json.dumps(text[:40])

def column(n):
    result = ''
    while n:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result

def ceil50(x):
    return int((x / 50).to_integral_value(rounding=ROUND_CEILING)) * 50

def floor50(x):
    return int((x / 50).to_integral_value(rounding=ROUND_FLOOR)) * 50
