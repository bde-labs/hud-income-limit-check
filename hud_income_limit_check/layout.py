from dataclasses import dataclass
from typing import Dict, List
import re
from . import rules

@dataclass(frozen=True)
class Area:
    row: int
    fips: str
    county: str
    name: str
    median: int
    values: Dict[str, int]

@dataclass
class Table:
    year: int
    median_header: str
    areas: List[Area]

def check_layout(file, sheet, report):
    header = sheet.rows.get(1, {})
    median = header.get(11)
    match = re.fullmatch(rules.MEDIAN, median.text) if median and median.kind == 'text' else None
    median_name = median.text if match else 'median<year>'
    names = rules.TEXT + ['metro', median_name] + rules.SIZED
    for index, name in enumerate(names, 1):
        cell = header.get(index)
        prefix = 'row 1 column %s ' % rules.column(index)
        if cell is None:
            problem = 'is empty; expected ' + name
        elif cell.kind != 'text':
            problem = 'is not a text cell; expected ' + name
        elif cell.text != name or (index == 11 and not match):
            problem = 'is %s; expected %s' % (rules.show(cell.text), name)
        else:
            continue
        report.add(file, '-', 'layout', 'error', prefix + problem)
        return None
    for index in sorted(header):
        if index > 35:
            report.add(file, '-', 'layout', 'error', 'row 1 column %s holds %s; only 35 columns are expected' % (rules.column(index), rules.show(header[index].text)))
            return None
    row_numbers = [n for n in sheet.rows if n > 1]
    if not row_numbers:
        report.add(file, '-', 'layout', 'error', 'the sheet has no area rows')
        return None
    areas = []
    seen = {}
    for row in range(2, max(row_numbers) + 1):
        cells = sheet.rows.get(row)
        if not cells:
            report.add(file, 'row-%d' % row, 'layout', 'error', 'row %d: the row is empty' % row)
            continue
        fcell = cells.get(1)
        fips = fcell.text if fcell and fcell.kind == 'text' else ''
        valid_fips = bool(re.fullmatch(rules.FIPS, fips))
        place = fips if valid_fips else 'row-%d' % row
        problems = []
        numbers: Dict[int, int] = {}
        for index, name in enumerate(names, 1):
            cell = cells.get(index)
            if not cell:
                problems.append(name + ' is empty')
            elif index <= 9 and cell.kind == 'number':
                problems.append('%s is stored as a number (%s), not as text%s' % (name, rules.show(cell.text), '; a leading zero may be lost' if index == 1 else ''))
            elif index <= 9 and cell.kind != 'text':
                problems.append(name + ' is not a text cell')
            elif index > 9 and cell.kind != 'number':
                problems.append(name + ' is not a number cell')
            elif index > 9:
                whole = rules.parse_whole(cell.text)
                if whole is None:
                    problems.append('%s %s is not a whole number' % (name, rules.show(cell.text)))
                else:
                    numbers[index] = whole
        for index in sorted(cells):
            if index > 35:
                problems.append('column %s holds a value; only 35 columns are expected' % rules.column(index))
        if fcell and fcell.kind == 'text':
            if not valid_fips:
                problems.append('fips %s is not 10 digits' % rules.show(fips))
            else:
                if fips in seen:
                    problems.append('fips %s also appears on row %d' % (fips, seen[fips]))
                else:
                    seen[fips] = row
                state, county = cells.get(3), cells.get(7)
                if state and county and state.kind == county.kind == 'text' and fips[:5] != state.text + county.text:
                    problems.append('fips %s starts with %s, but state and county give %s' % (fips, fips[:5], rules.show(state.text + county.text)))
        for problem in problems:
            report.add(file, place, 'layout', 'error', 'row %d: %s' % (row, problem))
        if not problems:
            areas.append(Area(row, fips, fips[:5], cells[6].text, numbers[11], {name: numbers[i] for i, name in enumerate(names, 1) if i >= 12}))
    year = int(match.group(1))
    report.add(file, '-', 'layout', 'info', 'sheet %s: year %d from column %s; %d areas' % (rules.show(sheet.name), year, median_name, len(row_numbers)))
    return Table(year, median_name, areas)
