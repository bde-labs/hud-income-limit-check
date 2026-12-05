from .model import Report
from .xlsx import read_workbook
from .layout import check_layout
from .limits import check_rows, check_size_factor, check_cap_floor

def check_files(workbook, prior=None, cap_percent='10'):
    sheet = read_workbook(*workbook)
    prior_sheet = read_workbook(*prior) if prior else None
    report = Report()
    table = check_layout(workbook[0], sheet, report)
    prior_table = check_layout(prior[0], prior_sheet, report) if prior else None
    if table is not None:
        check_rows(workbook[0], table, report)
        check_size_factor(workbook[0], table, report)
        if prior and prior_table is not None:
            check_cap_floor(workbook[0], table, prior[0], prior_table, cap_percent, report)
    return report
