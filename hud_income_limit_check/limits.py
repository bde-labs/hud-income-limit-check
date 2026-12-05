from decimal import Decimal
from . import rules

def check_rows(file, table, report):
    for area in table.areas:
        def add(check, message):
            report.add(file, area.fips, check, 'error', message)
        if area.median % 100:
            add('median-100', '%s %d is not a multiple of 100' % (table.median_header, area.median))
        for group in ('l50', 'l80'):
            for i in range(1, 9):
                key = '%s_%d' % (group, i)
                value = area.values[key]
                if value % 50:
                    add('step-50', '%s %d is not a multiple of 50' % (key, value))
        for group in ('l50', 'ELI', 'l80'):
            for i in range(2, 9):
                key, prev = '%s_%d' % (group, i), '%s_%d' % (group, i - 1)
                value, before = area.values[key], area.values[prev]
                if value < before or (group != 'ELI' and value == before):
                    add('order', '%s %d is %s %s %d' % (key, value, 'below' if group == 'ELI' else 'not above', prev, before))
        for i in range(1, 9):
            eli, low = 'ELI_%d' % i, 'l50_%d' % i
            if area.values[eli] > area.values[low]:
                add('eli-over', '%s %d is above %s %d' % (eli, area.values[eli], low, area.values[low]))

def check_size_factor(file, table, report):
    counts = [0, 0]
    for area in table.areas:
        items = []
        for gi, group in enumerate(('l50', 'l80')):
            for i in range(1, 9):
                if i == 4:
                    continue
                key = '%s_%d' % (group, i)
                expected = rules.ceil50(Decimal(rules.FACTORS[i-1]) * area.values[group + '_4'])
                if area.values[key] != expected:
                    counts[gi] += 1
                    items.append('%s %d (rule %d)' % (key, area.values[key], expected))
        if items:
            report.add(file, area.fips, 'size-factor-differs', 'info', ', '.join(items) + ' differ from the four-person limit times the size factor, rounded up to $50')
    n = 7 * len(table.areas)
    report.add(file, '-', 'size-factor', 'info', '%d of %d very low-income and %d of %d low-income values differ from the four-person limit times the size factor, rounded up to $50; the cap and floor can move a value (see --prior)' % (counts[0], n, counts[1], n))

def check_cap_floor(file, table, prior_file, prior, cap_percent, report):
    if prior.year != table.year - 1:
        report.add(prior_file, '-', 'prior-year', 'warning', 'the prior workbook is for %d; expected %d' % (prior.year, table.year - 1))
    prior_by_fips = {a.fips: a for a in prior.areas}
    matches = {}
    used = set()
    for a in table.areas:
        if a.fips in prior_by_fips:
            matches[a.fips] = prior_by_fips[a.fips]
            used.add(a.fips)
    n1 = len(matches)
    current_keys, prior_keys = {}, {}
    for a in table.areas:
        if a.fips not in matches:
            current_keys.setdefault((a.county, a.name), []).append(a)
    for a in prior.areas:
        if a.fips not in used:
            prior_keys.setdefault((a.county, a.name), []).append(a)
    for key, current in current_keys.items():
        old = prior_keys.get(key, [])
        if len(current) == len(old) == 1:
            matches[current[0].fips] = old[0]
            used.add(old[0].fips)
    n2 = len(matches) - n1
    for areas, path, other, condition in ((table.areas, file, 'prior workbook', lambda a: a.fips not in matches), (prior.areas, prior_file, 'workbook', lambda a: a.fips not in used)):
        for a in areas:
            if condition(a):
                report.add(path, a.fips, 'unmatched-area', 'warning', 'no area in the %s has this fips or county code %s with area name %s' % (other, a.county, rules.show(a.name)))
    multiplier = Decimal(1) + Decimal(cap_percent) / 100
    compared = atcap = atfloor = 0
    for a in table.areas:
        if a.fips not in matches:
            continue
        old = matches[a.fips]
        for group in ('l50', 'l80'):
            four = a.values[group + '_4']
            for i in range(1, 9):
                key = '%s_%d' % (group, i)
                value, last = a.values[key], old.values[key]
                cap = rules.floor50(Decimal(last) * multiplier)
                floor = rules.ceil50(Decimal(last) * rules.FLOOR)
                factor = rules.ceil50(Decimal(rules.FACTORS[i-1]) * four)
                expected = min(cap, max(floor, factor))
                compared += 1
                if key == 'l50_4':
                    atcap += value == cap
                    atfloor += value == floor
                if value != expected:
                    if cap < max(floor, factor):
                        why = "the cap: last year's %d times %s, rounded down to $50" % (last, multiplier)
                    elif floor > factor:
                        why = "the floor: last year's %d times 0.95, rounded up to $50" % last
                    else:
                        why = '%s times the four-person %d, rounded up to $50' % (rules.FACTORS[i-1], four)
                    report.add(file, a.fips, 'cap-floor', 'error', '%s is %d; the rule gives %d (%s)' % (key, value, expected, why))
    report.add(file, '-', 'cap-floor', 'info', '%d areas matched by fips and %d by county code and area name; %d values compared with a %s%% cap; at-cap %d at-floor %d for the four-person very low-income limit' % (n1, n2, compared, cap_percent, atcap, atfloor))
