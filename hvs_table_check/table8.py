from dataclasses import dataclass
from typing import Dict, Tuple
from .labels import LABELS, QUARTERS, YEAR_RE, WHOLE_RE, FIRST_YEAR, LAST_YEAR, clean_label, vintage_key


@dataclass
class Table8:
    complete: Dict[Tuple[int, int, str], Dict[str, int]]
    blocks: int
    columns: int


def read_table8(file, sheet, report):
    rows = sheet.row_numbers()
    complete, seen, leading, loose = {}, {}, [], []
    blocks = columns = i = 0
    skipping = False
    def error(period, vintage, message):
        report.add(file, period, vintage, 'layout', 'error', message)
    def find_orphan_data(row_list):
        label_pos = {label: pos for pos, label in enumerate(LABELS)}
        positions = []
        has_counts = []
        for row in row_list:
            c1 = sheet.get(row, 1)
            positions.append(label_pos.get(clean_label(c1.text)) if c1 is not None and c1.kind == 's' else None)
            has_counts.append(any(col >= 2 and cell.kind == 'n' and WHOLE_RE.fullmatch(cell.text.strip()) for col, cell in sheet.row(row)))
        for j, pos in enumerate(positions):
            if pos is None:
                continue
            need = 2 if pos == 0 else 3
            if (pos + need <= len(LABELS)
                    and positions[j:j + need] == list(range(pos, pos + need))
                    and sum(1 for flag in has_counts[j:j + need] if flag) >= 2):
                return row_list[j]
        return None
    def flush():
        if leading:
            orphan = find_orphan_data(leading)
            if orphan is not None:
                error('-', '-', 'row {} looks like leading table data without a valid year and quarter header'.format(orphan))
            leading.clear()
        for row in loose:
            error('-', '-', 'row {} is between year blocks but is not part of one'.format(row))
        loose.clear()
    def quarter(row):
        cells = sheet.row(row)
        return len(cells) == 4 and all(col != 1 and (cell.text.strip()[1:] if cell.text.strip().startswith('*') else cell.text.strip()) == q + ' Qtr'
                                       for (col, cell), q in zip(cells, QUARTERS))
    while i < len(rows):
        n = rows[i]
        cells = sheet.row(n)
        match = YEAR_RE.fullmatch(cells[0][1].text.strip()) if len(cells) == 1 and cells[0][0] != 1 and cells[0][1].kind != 'x' else None
        if not match:
            if sheet.get(n, 1) is None and quarter(n + 1):
                flush()
                error('-', '-', 'block at row {}: the row above the quarter headers does not hold exactly one visible year'.format(n))
                skipping = True
                i += 2
                continue
            elif quarter(n):
                flush()
                error('-', '-', 'block at row {}: quarter headers have no valid year row above them'.format(n))
                skipping = True
            elif not skipping:
                if blocks:
                    loose.append(n)
                else:
                    leading.append(n)
            i += 1
            continue
        flush()
        skipping = False
        year = int(match.group(1))
        vintage = 'r' + match.group(2) if match.group(2) else 'orig'
        prefix = 'block at row {}: '.format(n)
        if not quarter(n + 1):
            error('-', vintage, prefix + 'row {} is not the four quarter headers 1st Qtr to 4th Qtr'.format(n + 1))
            skipping = True
            i += 1
            continue
        cols = [col for col, cell in sheet.row(n + 1)]
        i += 2
        values = [[] for col in cols]
        failed = False
        for label in LABELS:
            if i >= len(rows):
                message = 'the sheet ends before the label ' + label
            else:
                r = rows[i]
                cell = sheet.get(r, 1)
                message = None
                if cell is None or cell.kind != 's' or clean_label(cell.text) != label:
                    message = 'row {} should be the label {}'.format(r, label)
                elif any(col != 1 and col not in cols for col, cell in sheet.row(r)):
                    message = 'row {} has a value outside the quarter columns'.format(r)
                else:
                    for j, col in enumerate(cols):
                        cell = sheet.get(r, col)
                        if cell is None:
                            values[j].append(None)
                        elif cell.kind != 'n' or not WHOLE_RE.fullmatch(cell.text.strip()):
                            message = 'row {} ({}) holds a value that is not a whole number stored as a number'.format(r, label)
                            break
                        else:
                            values[j].append(int(cell.text.strip()))
            if message:
                error('-', vintage, prefix + message)
                skipping = failed = True
                break
            i += 1
        if failed:
            continue
        blocks += 1
        if not FIRST_YEAR <= year <= LAST_YEAR:
            error('-', vintage, prefix + 'year {} is outside 1965 to 2099'.format(year))
            continue
        for j, vals in enumerate(values):
            columns += 1
            q = j + 1
            period = '{}Q{}'.format(year, q)
            key = (year, q, vintage)
            if key in seen:
                error(period, vintage, 'this quarter already appears in the block at row {}'.format(seen[key]))
                continue
            seen[key] = n
            if all(v is None for v in vals):
                report.add(file, period, vintage, 'placeholder', 'info', 'all 14 values are empty')
            elif any(v is None for v in vals):
                error(period, vintage, 'some of the 14 values are empty')
            else:
                complete[key] = dict(zip(LABELS, vals))
    if leading:
        orphan = find_orphan_data(leading)
        if orphan is not None:
            error('-', '-', 'row {} looks like leading table data without a valid year and quarter header'.format(orphan))
    if loose:
        orphan = find_orphan_data(loose)
        if orphan is not None:
            error('-', '-', 'row {} looks like trailing table data without a valid year and quarter header'.format(orphan))
    if not blocks:
        error('-', '-', 'no year block was found')
    grouped = {}
    for y, q, vintage in seen:
        grouped.setdefault((y, q), []).append(vintage)
    periods = sorted(grouped)
    for y, q in periods:
        vintages = sorted(grouped[y, q], key=vintage_key)
        if len(vintages) > 1:
            report.add(file, '{}Q{}'.format(y, q), '-', 'revised', 'info', 'published in vintages ' + ', '.join(vintages))
    report.add(file, '-', '-', 'layout', 'info', '{} blocks, {} quarter columns, {} distinct quarters, {} complete columns, {} cells hidden inside merged ranges ignored'.format(blocks, columns, len(periods), len(complete), sheet.hidden))
    return Table8(complete, blocks, columns)


def check_hierarchy(file, table, report):
    identities = [('all', 'All housing units', ('Vacant', 'Total occupied')),
                  ('occupied', 'Total occupied', ('Owner', 'Renter')),
                  ('vacant', 'Vacant', ('Year-round vacant', 'Seasonal')),
                  ('year-round', 'Year-round vacant', ('For rent', 'For sale only', 'Rented or sold', 'Held off market')),
                  ('held-off-market', 'Held off market', ("Occ'l use", 'URE', 'Other'))]
    for y, q, v in sorted(table.complete, key=lambda k: (k[0], k[1], vintage_key(k[2]))):
        vals = table.complete[y, q, v]
        for name, parent, parts in identities:
            total = sum(vals[p] for p in parts)
            diff = vals[parent] - total
            if abs(diff) <= 2:
                continue
            message = '{}: {} {} but {} = {} (difference {:+d})'.format(name, parent, vals[parent], ' + '.join('{} {}'.format(p, vals[p]) for p in parts), total, diff)
            pre = name == 'year-round' and y < 1973
            if pre:
                message += '; footnote 1: before 1973 the types do not add to the total'
            report.add(file, '{}Q{}'.format(y, q), v, 'sum-pre1973' if pre else 'sum', 'info' if pre else 'error', message)
