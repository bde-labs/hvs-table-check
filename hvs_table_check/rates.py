from dataclasses import dataclass
from decimal import Decimal, localcontext, ROUND_HALF_UP
from typing import List, Optional
from .labels import YEAR_RE, RATE_RE, QUARTERS, clean_label, vintage_key

TENTH = Decimal('0.1')


@dataclass(frozen=True)
class Rate:
    year: int
    quarter: int
    vintage: str
    value: Decimal


def _read(file, sheet, report, shape):
    header = 'Year and Area' if shape == 'us' else 'Year and Quarter'
    rows = sheet.row_numbers()
    h = next((r for r in rows if sheet.get(r, 1) is not None and sheet.get(r, 1).kind == 's' and ' '.join(sheet.get(r, 1).text.split()) == header), None)
    def error(period, vintage, message):
        report.add(file, period, vintage, 'layout', 'error', message)
    if h is None:
        error('-', '-', 'no {} header row'.format(header))
        return []
    def text(row, col):
        cell = sheet.get(row, col)
        return ' '.join(cell.text.split()) if cell else ''
    if shape == 'us' and [text(h, c) for c in range(2, 6)] != ['First Quarter', 'Second Quarter', 'Third Quarter', 'Fourth Quarter']:
        error('-', '-', 'row {}: columns B to E are not First Quarter to Fourth Quarter'.format(h))
        return []
    if shape == 'quarters' and text(h, 2) != 'United States':
        error('-', '-', 'row {}: column B is not United States'.format(h))
        return []
    def is_rate_cell(cell):
        if cell is None or cell.kind == 'x':
            return False
        body = cell.text.strip()
        if body == 'NA':
            return True
        if body.startswith('*'):
            body = body[1:]
        return bool(RATE_RE.fullmatch(body))
    def is_year_row(row):
        cells = sheet.row(row)
        return YEAR_RE.fullmatch(cells[0][1].text.strip()) if len(cells) == 1 and cells[0][0] == 1 and cells[0][1].kind != 'x' else None
    result, seen = [], {}
    skipping_block = False
    i = rows.index(h) + 1
    while i < len(rows):
        r = rows[i]
        match = is_year_row(r)
        if not match:
            if not skipping_block:
                c1 = sheet.get(r, 1)
                actual = clean_label(c1.text) if c1 and c1.kind == 's' else ''
                if shape == 'us':
                    if actual == 'United States':
                        error('-', '-', 'row {}: United States rate row has no valid year header above it'.format(r))
                else:
                    q_label = actual.rstrip('*').strip('. \u2026')
                    if q_label in QUARTERS or (q_label != '' and is_rate_cell(sheet.get(r, 2))):
                        error('-', '-', 'row {}: quarter rate row has no valid year header above it'.format(r))
                        skipping_block = True
            i += 1
            continue
        skipping_block = False
        year = int(match.group(1))
        vintage = 'r' + match.group(2) if match.group(2) else 'orig'
        i += 1
        taken = []
        wanted = ['United States'] if shape == 'us' else QUARTERS
        for idx, label in enumerate(wanted):
            if i >= len(rows):
                break
            row = rows[i]
            cell = sheet.get(row, 1)
            actual = clean_label(cell.text) if cell and cell.kind == 's' else ''
            if shape == 'quarters':
                actual = actual.rstrip('*').strip('. \u2026')
            if actual != label:
                if shape == 'quarters' and taken and not is_year_row(row):
                    remaining = set(QUARTERS[idx:])
                    k = i
                    unexpected = False
                    while k < len(rows) and not is_year_row(rows[k]):
                        rk = rows[k]
                        if any(col >= 2 and is_rate_cell(c) for col, c in sheet.row(rk)):
                            unexpected = True
                            break
                        c1 = sheet.get(rk, 1)
                        lbl = clean_label(c1.text).rstrip('*').strip('. \u2026') if c1 and c1.kind == 's' else ''
                        if lbl in remaining:
                            unexpected = True
                            break
                        k += 1
                    if unexpected:
                        error('-', vintage, 'block at row {}: row {} should be {}'.format(r, row, label))
                        skipping_block = True
                break
            taken.append(row)
            i += 1
        if not taken:
            error('-', vintage, 'block at row {}: the row after the year is not {}'.format(r, wanted[0]))
            if shape == 'quarters':
                skipping_block = True
            continue
        for j in range(4 if shape == 'us' else len(taken)):
            row = taken[0] if shape == 'us' else taken[j]
            cell = sheet.get(row, j + 2 if shape == 'us' else 2)
            if cell is None:
                continue
            body = '?' if cell.kind == 'x' else cell.text.strip()
            if body == 'NA':
                continue
            if body.startswith('*'):
                body = body[1:]
            period = '{}Q{}'.format(year, j + 1)
            if not RATE_RE.fullmatch(body):
                error(period, vintage, 'row {}: the United States rate is not a number like 63.1'.format(row))
                continue
            key = (year, j + 1, vintage)
            if key in seen:
                error(period, vintage, 'this quarter already appears at row {}'.format(seen[key]))
                continue
            seen[key] = row
            with localcontext() as ctx:
                ctx.prec = 60
                value = Decimal(body).quantize(TENTH, rounding=ROUND_HALF_UP)
            result.append(Rate(year, j + 1, vintage, value))
    if not result:
        error('-', '-', 'no United States rate was found')
    return result


def read_homeownership(file, sheet, report) -> List[Rate]:
    return _read(file, sheet, report, 'us')


def read_homeowner_vacancy(file, sheet, report) -> List[Rate]:
    return _read(file, sheet, report, 'quarters')


def recompute(kind, values) -> Optional[Decimal]:
    num = values['Owner'] if kind == 'homeownership' else values['For sale only']
    den = values['Total occupied'] if kind == 'homeownership' else values['Owner'] + num
    if not den:
        return None
    with localcontext() as ctx:
        ctx.prec = 60
        return (Decimal(100) * Decimal(num) / Decimal(den)).quantize(TENTH, rounding=ROUND_HALF_UP)


def compare(file, kind, rates, table, report):
    name = 'homeownership rate' if kind == 'homeownership' else 'homeowner vacancy rate'
    compared = unmatched = 0
    by_period = {}
    for (year, quarter, vintage), values in table.complete.items():
        value = recompute(kind, values)
        if value is not None:
            by_period.setdefault((year, quarter), []).append((vintage, value))
    for rate in sorted(rates, key=lambda r: (r.year, r.quarter, vintage_key(r.vintage))):
        options = sorted(by_period.get((rate.year, rate.quarter), []), key=lambda item: vintage_key(item[0]))
        if not options:
            unmatched += 1
            continue
        compared += 1
        revised = [item for item in options if item[0] != 'orig']
        original = [item for item in options if item[0] == 'orig']
        own = revised[-1] if rate.vintage != 'orig' and revised else original[0] if original else options[0]
        if abs(own[1] - rate.value) <= TENTH:
            continue
        others = [v for v, value in options if v != own[0] and abs(value - rate.value) <= TENTH]
        listing = ', '.join('{} ({})'.format(value, v) for v, value in options)
        period = '{}Q{}'.format(rate.year, rate.quarter)
        if others:
            message = 'published {} {} matches Table 8 {} but not its own pair {}; Table 8 gives {}'.format(name, rate.value, ', '.join(others), own[0], listing)
            report.add(file, period, rate.vintage, 'rate-vintage', 'info', message)
        else:
            message = 'published {} {} but Table 8 gives {}'.format(name, rate.value, listing)
            report.add(file, period, rate.vintage, 'rate', 'warning', message)
    report.add(file, '-', '-', 'rates', 'info', '{} published {} values compared with Table 8; {} have no complete Table 8 quarter'.format(compared, name, unmatched))
