import io
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass

MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
SHEET = 'xl/worksheets/sheet1.xml'
STRINGS = 'xl/sharedStrings.xml'
MAX_PART = 64 * 1024 * 1024
MAX_CELLS = 200000
MAX_MERGES = 1000
MAX_MERGE_AREA = 10000
REF_RE = re.compile(r'([A-Z]{1,3})([1-9][0-9]{0,6})')
RANGE_RE = re.compile(r'([A-Z]{1,3}[1-9][0-9]{0,6}):([A-Z]{1,3}[1-9][0-9]{0,6})')


class WorkbookError(Exception):
    pass


@dataclass(frozen=True)
class Cell:
    kind: str
    text: str


class Sheet:
    def __init__(self, cells, hidden):
        self.cells = cells
        self.hidden = hidden
        self.rows = {}
        for (row, col), cell in cells.items():
            self.rows.setdefault(row, []).append((col, cell))
        for row in self.rows.values():
            row.sort(key=lambda item: item[0])

    def row_numbers(self):
        return sorted(self.rows)

    def row(self, n):
        return self.rows.get(n, [])

    def get(self, row, col):
        return self.cells.get((row, col))


def parse_ref(ref):
    match = REF_RE.fullmatch(ref)
    if not match:
        raise WorkbookError('a cell reference is not like B12')
    col = 0
    for char in match.group(1):
        col = col * 26 + ord(char) - ord('A') + 1
    return int(match.group(2)), col


def _text(element):
    if element is None:
        return ''
    direct = element.find(MAIN + 't')
    if direct is not None:
        return direct.text or ''
    return ''.join((t.text or '') for run in element.findall(MAIN + 'r')
                   for t in run.findall(MAIN + 't'))


def read_sheet(data):
    try:
        package = zipfile.ZipFile(io.BytesIO(data))
    except Exception:
        raise WorkbookError('not a zip package')
    def part(name, required):
        try:
            info = package.getinfo(name)
        except KeyError:
            if required:
                raise WorkbookError('the package has no ' + name)
            return None
        if info.file_size > MAX_PART:
            raise WorkbookError(name + ' is larger than 64 MiB')
        try:
            raw = package.read(info)
        except Exception:
            raise WorkbookError(name + ' cannot be unpacked')
        if b'\x00' in raw:
            raise WorkbookError(name + ' is not UTF-8 XML')
        if b'<!DOCTYPE' in raw or b'<!ENTITY' in raw:
            raise WorkbookError(name + ' has a DOCTYPE or ENTITY declaration')
        try:
            return ET.fromstring(raw)
        except Exception:
            raise WorkbookError(name + ' is not well-formed XML')
    with package:
        root = part(SHEET, True)
        strings_root = part(STRINGS, False)
    strings = [] if strings_root is None else [_text(si) for si in strings_root.findall(MAIN + 'si')]
    cells = {}
    seen = set()
    for node in root.iter(MAIN + 'c'):
        ref = node.get('r')
        if ref is None:
            raise WorkbookError('a cell has no reference')
        pos = parse_ref(ref)
        if pos in seen:
            raise WorkbookError('cell ' + ref + ' appears twice')
        seen.add(pos)
        kind = node.get('t', 'n')
        v = node.find(MAIN + 'v')
        text = _text(node.find(MAIN + 'is')) if kind == 'inlineStr' else (v.text or '' if v is not None else '')
        if kind == 's':
            if not re.fullmatch(r'[0-9]{1,9}', text) or int(text) >= len(strings):
                raise WorkbookError('cell ' + ref + ' points to a missing shared string')
            text = strings[int(text)]
        if text.strip():
            cells[pos] = Cell('n' if kind == 'n' else 's' if kind in ('s', 'str', 'inlineStr') else 'x', text)
            if len(cells) > MAX_CELLS:
                raise WorkbookError('the sheet has more than 200000 non-empty cells')
    merges = root.findall(MAIN + 'mergeCells/' + MAIN + 'mergeCell')
    if len(merges) > MAX_MERGES:
        raise WorkbookError('the sheet has more than 1000 merged ranges')
    hidden = 0
    for merge in merges:
        match = RANGE_RE.fullmatch(merge.get('ref', ''))
        if not match:
            raise WorkbookError('a merged range is not like B6:E6')
        r1, c1 = parse_ref(match.group(1))
        r2, c2 = parse_ref(match.group(2))
        if r2 < r1 or c2 < c1:
            raise WorkbookError('a merged range is reversed')
        if (r2-r1+1)*(c2-c1+1) > MAX_MERGE_AREA:
            raise WorkbookError('a merged range covers more than 10000 cells')
        for row in range(r1, r2+1):
            for col in range(c1, c2+1):
                if (row, col) != (r1, c1) and (row, col) in cells:
                    del cells[row, col]
                    hidden += 1
    return Sheet(cells, hidden)
