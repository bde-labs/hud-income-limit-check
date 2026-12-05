import json
import re
from decimal import Decimal
from . import rules
from .checks import check_files
from .xlsx import InputError

USAGE = 'usage: python3 -B -m hud_income_limit_check [--json] [--prior LAST_YEAR.xlsx] [--cap-percent 10] FILE.xlsx'
FOOTER = "not checked: the four-person limits themselves (they need HUD's median, rent and poverty data); extremely low-income amounts beyond their order and the very low-income ceiling; nine or more people; whether any household qualifies. HUD's published workbook is the authority; this is not lending, housing, eligibility or legal advice."

def open_file(path):
    try:
        return open(path, 'rb')
    except OSError:
        raise InputError(path, 'cannot read the file')

def render(report):
    lines = ['%s %s %s %s: %s' % (f.file, f.place, f.check_id, f.severity, f.message) for f in report.findings]
    lines.extend('%s - %s %s: %d more not shown' % (file, check, severity, count) for (file, check, severity), count in report.not_shown.items())
    lines.append('result errors=%d warnings=%d infos=%d' % (report.counts['error'], report.counts['warning'], report.counts['info']))
    lines.append(FOOTER)
    return '\n'.join(lines) + '\n'

def to_json(workbook, prior, report):
    return {'files': {'workbook': workbook, 'prior': prior},
            'findings': [{'file': f.file, 'place': f.place, 'check': f.check_id, 'severity': f.severity, 'message': f.message} for f in report.findings],
            'not_shown': [{'file': file, 'check': check, 'severity': severity, 'count': count} for (file, check, severity), count in report.not_shown.items()],
            'errors': report.counts['error'], 'warnings': report.counts['warning'], 'infos': report.counts['info'], 'not_checked': FOOTER}

def main(argv, stdout, stderr, opener=open_file):
    path = prior = cap = None
    json_mode = False
    problem = None
    i = 0
    while i < len(argv):
        arg = argv[i]
        if arg == '--json':
            if json_mode:
                problem = '--json given twice'
                break
            json_mode = True
        elif arg in ('--prior', '--cap-percent'):
            if (arg == '--prior' and prior is not None) or (arg == '--cap-percent' and cap is not None):
                problem = arg + ' given twice'
                break
            if i + 1 == len(argv):
                problem = arg + ' needs a value'
                break
            i += 1
            if arg == '--prior':
                prior = argv[i]
            else:
                cap = argv[i]
        elif arg.startswith('-') or path is not None:
            problem = 'unexpected argument ' + rules.show(arg)
            break
        else:
            path = arg
        i += 1
    if problem is None:
        if path is None:
            problem = 'a workbook file is required'
        elif cap is not None and (not re.fullmatch(rules.CAP_PERCENT, cap) or Decimal(cap) == 0):
            problem = '--cap-percent %s is not a number above 0 and below 100 with at most 4 decimals' % rules.show(cap)
        elif cap is not None and prior is None:
            problem = '--cap-percent needs --prior'
    if problem is not None:
        stderr.write('error: %s\n%s\n' % (problem, USAGE))
        return 2
    opened = []
    try:
        current = opener(path)
        opened.append(current)
        old = None
        if prior is not None:
            old = opener(prior)
            opened.append(old)
        report = check_files((path, current), (prior, old) if old is not None else None, cap if cap is not None else '10')
    except InputError as exc:
        stderr.write('%s: input error: %s\n' % (exc.file, exc.message))
        return 2
    finally:
        for stream in opened:
            stream.close()
    stdout.write(json.dumps(to_json(path, prior, report), indent=2) + '\n' if json_mode else render(report))
    return 1 if report.has_error else 0

def main_cli():
    import sys
    return main(sys.argv[1:], sys.stdout, sys.stderr)
