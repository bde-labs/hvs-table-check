import json
from .model import Report
from .xlsx import read_sheet, WorkbookError
from .table8 import read_table8, check_hierarchy
from .rates import read_homeownership, read_homeowner_vacancy, compare

USAGE = 'usage: python3 -B -m hvs_table_check [--json] [--homeownership TABLE14.xlsx] [--homeowner-vacancy TABLE2.xlsx] TABLE8.xlsx'
FOOTER = 'not checked: Tables 1, 3 to 7 and 9 to 13, regions, rental vacancy rates, margins of error, seasonal adjustment, what any number means for the housing market'


class InputError(Exception):
    pass


def show(text):
    return text.encode('utf-8', 'backslashreplace').decode('utf-8')


def parse_args(argv):
    as_json = False
    options = {}
    positional = []
    i = 0
    while i < len(argv):
        arg = argv[i]
        if arg == '--json':
            if as_json:
                return '--json given twice'
            as_json = True
        elif arg in ('--homeownership', '--homeowner-vacancy'):
            if arg in options:
                return arg + ' given twice'
            if i + 1 == len(argv):
                return arg + ' needs a file name'
            i += 1
            options[arg] = argv[i]
        elif arg.startswith('-'):
            return 'unexpected option "{}"'.format(show(arg))
        else:
            positional.append(arg)
        i += 1
    if len(positional) != 1:
        return 'exactly one TABLE8.xlsx is required'
    return as_json, options, positional[0]


def read_file(path):
    try:
        with open(path, 'rb') as f:
            return f.read()
    except OSError:
        raise InputError('cannot read the file')


def main(argv, stdout, stderr, reader=read_file):
    args = parse_args(argv)
    if isinstance(args, str):
        stderr.write('error: {}\n{}\n'.format(args, USAGE))
        return 2
    as_json, options, path = args
    report = Report()
    def output(input_error=None):
        errors, warnings, infos = (report.count(s) for s in ('error', 'warning', 'info'))
        if as_json:
            payload = {'input_error': input_error, 'findings': [dict(file=f.file, period=f.period, vintage=f.vintage, check=f.check_id, severity=f.severity, message=f.message) for f in report.findings], 'errors': errors, 'warnings': warnings, 'infos': infos, 'counts': report.counts(), 'not_checked': FOOTER}
            json.dump(payload, stdout, indent=2, sort_keys=True)
            stdout.write('\n')
        elif input_error is None:
            for f in report.findings:
                stdout.write('{} {} {} {} {}: {}\n'.format(f.file, f.period, f.vintage, f.check_id, f.severity, f.message))
            stdout.write('result errors={} warnings={} infos={}\n'.format(errors, warnings, infos))
            stdout.write('counts ' + ' '.join('{}={}'.format(k, v) for k, v in report.counts().items()) + '\n')
            stdout.write(FOOTER + '\n')
    sheets = {}
    paths = [path] + [options[k] for k in ('--homeownership', '--homeowner-vacancy') if k in options]
    for name in paths:
        try:
            sheets[name] = read_sheet(reader(name))
        except (InputError, WorkbookError) as exc:
            reason = str(exc) if isinstance(exc, InputError) else 'not a readable workbook: ' + str(exc)
            line = '{}: input error: {}'.format(show(name), reason)
            stderr.write(line + '\n')
            if as_json:
                output(line)
            return 2
    table = read_table8(show(path), sheets[path], report)
    check_hierarchy(show(path), table, report)
    for option, kind, read in (('--homeownership', 'homeownership', read_homeownership), ('--homeowner-vacancy', 'homeowner-vacancy', read_homeowner_vacancy)):
        if option in options:
            name = options[option]
            compare(show(name), kind, read(show(name), sheets[name], report), table, report)
    output()
    return 1 if report.count('error') else 0

def main_cli():
    import sys
    return main(sys.argv[1:], sys.stdout, sys.stderr)
