"""Bounded fast path for large, flat shared-string worksheets.

Only accept the simple XML layout emitted by Excel/WPS. Openpyxl handles
other layouts, formulas, numbers, inline strings and custom cell types.
"""
from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path
import re
import shutil
from xml.parsers import expat
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.reader.excel import ExcelReader
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.xml.constants import SHARED_STRINGS, SHEET_MAIN_NS

MIN_FILE_BYTES = 8 * 1024 * 1024
MAX_XML_BYTES = 384 * 1024 * 1024


class _Unsupported(Exception):
    """Restart with the general reader before returning any rows or changes."""


def _strings(archive, part):
    """Decode XML entities and preserve whitespace without building a tree."""
    strings = []
    in_text = False

    def start(tag, attrs):
        nonlocal in_text
        if tag == 'si':
            strings.append('')
        elif tag == 't':
            in_text = True
        elif tag != 'sst':
            raise _Unsupported

    def data(text):
        if in_text:
            strings[-1] += text

    def end(tag):
        nonlocal in_text
        if tag == 't':
            in_text = False
            # Same Excel escape handling as openpyxl.reader.strings.
            strings[-1] = strings[-1].replace('x005F_', '')

    parser = expat.ParserCreate()
    parser.buffer_text = True
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = data
    with archive.open(part) as stream:
        while block := stream.read(1024 * 1024):
            parser.Parse(block, False)
        parser.Parse(b'', True)
    return strings


# Validate every cell, including unselected columns. Only then is it safe to
# project references without converting the other columns to Python objects.
_CELL = rb'<c r="([A-Z]{1,3})([0-9]+)"( s="[0-9]+")? t="s"><v>([0-9]+)</v></c>'
_ROW = re.compile(rb'<row r="([0-9]+)"[^<>]*>(?:<c r="[A-Z]{1,3}\1"(?: s="[0-9]+")? t="s"><v>[0-9]+</v></c>)+</row>')
_CELL_PATTERN = re.compile(_CELL)


def _worksheet(archive, part, columns, headers, editing, max_row):
    selected = b'|'.join(get_column_letter(c).encode() for c in columns)
    references = re.compile(rb'<c r="(' + selected + rb')[0-9]+"(?: s="[0-9]+")? t="s"><v>([0-9]+)</v>')
    names = selected.split(b'|')
    data = archive.read(part)
    start = data.find(b'<sheetData>')
    if start < 0:
        raise _Unsupported
    prefix = data[:start]
    if b'<!' in prefix or f'xmlns="{SHEET_MAIN_NS}"'.encode() not in prefix:
        raise _Unsupported
    end = data.rfind(b'</sheetData>')
    if end < start or b'mergeCells' in data[end:] or b'hyperlinks' in data[end:]:
        raise _Unsupported
    rows = []
    offsets = {}
    position = start + len(b'<sheetData>')
    previous = 0
    while position < end:
        match = _ROW.match(data, position)
        if match is None:
            raise _Unsupported
        number = int(match[1])
        if number <= previous or number > max_row:
            raise _Unsupported
        previous = number
        if number > headers:
            cells = dict(references.findall(data, position, match.end()))
            values = tuple(int(cells[name]) if name in cells else None for name in names)
            rows.append((number, values))
            if editing:
                offsets[number] = match.span()
        position = match.end()
    return rows, offsets, data if editing else b''


@dataclass
class TextSheet:
    path: Path
    title: str
    part: str
    strings: list[str]
    rows: list[tuple[int, tuple[int | None, ...]]]
    offsets: dict[int, tuple[int, int]]
    xml: bytes
    signature: tuple
    strings_part: str
    changes: dict[int, dict[int, str]] = field(default_factory=dict)

    def values(self):
        for number, refs in self.rows:
            yield number, tuple(self.strings[index] if index is not None else None for index in refs)

    def _updated_row(self, number, row):
        cells = {column_index_from_string(cell[1].decode()): cell for cell in _CELL_PATTERN.finditer(row)}
        parts = {col: cell[0] for col, cell in cells.items()}
        for col, value in self.changes[number].items():
            style = (cells[col][3] or b'') if col in cells else b''
            address = f'{get_column_letter(col)}{number}'
            text = escape(value).replace('\r', '&#13;')
            if value:
                parts[col] = (f'<c r="{address}"{style.decode()} t="inlineStr">'
                              f'<is><t xml:space="preserve">{text}</t></is></c>').encode()
            else:
                parts[col] = f'<c r="{address}"{style.decode()}/>'.encode()
        opening = row[:row.index(b'>') + 1]
        # The optional span hint can be stale after a new column is inserted.
        opening = re.sub(rb' spans="[^"]*"', b'', opening)
        return opening + b''.join(parts[col] for col in sorted(parts)) + b'</row>'

    def _write_sheet(self, stream):
        original = memoryview(self.xml)
        position = 0
        for number in sorted(self.changes):
            start, end = self.offsets[number]
            stream.write(original[position:start])
            stream.write(self._updated_row(number, self.xml[start:end]))
            position = end
        stream.write(original[position:])

    def save(self, destination):
        with ZipFile(self.path) as source, ZipFile(destination, 'w', ZIP_DEFLATED, compresslevel=1) as output:
            if self.signature != _signature(source):
                raise ValueError('目标工作簿在同步期间已变更，请重新运行。')
            for item in source.infolist():
                if (item.filename == self.strings_part and not item.flag_bits
                        and item.extract_version < 45 and not item.extra):
                    _copy_strings(source, output, item)
                    continue
                with output.open(item.filename, 'w') as stream:
                    if item.filename == self.part:
                        self._write_sheet(stream)
                    else:
                        with source.open(item) as original:
                            shutil.copyfileobj(original, stream, 1024 * 1024)


def _copy_strings(source, output, item):
    # This is the one large, unchanged member whose CRC we have already
    # verified in full. Avoid recompressing it. ZipFile writes the directory.
    member = copy(item)
    with source.open(item):
        # Opening the member validates the local header and positions the
        # shared stream at the start of the compressed payload.
        member.header_offset = output.fp.tell()
        output.fp.write(member.FileHeader())
        remaining = item.compress_size
        while remaining:
            block = source.fp.read(min(remaining, 1024 * 1024))
            if not block:
                raise ValueError('工作簿压缩数据不完整。')
            output.fp.write(block)
            remaining -= len(block)
    output.start_dir = output.fp.tell()
    output.filelist.append(member)
    output.NameToInfo[member.filename] = member


def _signature(archive):
    return tuple((part.filename, part.file_size, part.CRC) for part in archive.infolist())


def source_version(path):
    info = path.stat()
    if info.st_size < MIN_FILE_BYTES:
        return None
    with ZipFile(path) as archive:
        return info.st_size, info.st_mtime_ns, _signature(archive)


def read_text_sheet(path, sheet, columns, headers, *, editing=False):
    if path.stat().st_size < MIN_FILE_BYTES or len(columns) > 64:
        return None
    # Use openpyxl's workbook selection, relationships and dimensions, but defer
    # the costly string table and cell objects until the layout is known.
    reader = ExcelReader(path, read_only=True, keep_links=False)
    with closing(reader.archive) as archive:
        reader.read_manifest()
        shared = reader.package.find(SHARED_STRINGS)
        if shared is None:
            return None
        reader.read_workbook()
        with closing(reader.wb) as book:
            reader.read_worksheets()
            worksheet = book[sheet] if sheet and sheet in book.sheetnames else book.active
            if worksheet is None or (sheet and worksheet.title != sheet):
                return None
            part = getattr(worksheet, '_worksheet_path', None)
            if not part or not worksheet.max_row or not worksheet.max_column or worksheet.max_column < max(columns):
                return None
            strings_part = shared.PartName.lstrip('/')
            if max(archive.getinfo(name).file_size for name in (part, strings_part)) > MAX_XML_BYTES:
                return None
            try:
                with ThreadPoolExecutor(max_workers=1) as executor:
                    future = executor.submit(_strings, archive, strings_part)
                    rows, offsets, xml = _worksheet(archive, part, columns, headers, editing, worksheet.max_row)
                    strings = future.result()
            except _Unsupported:
                return None
            return TextSheet(path, worksheet.title, part, strings, rows, offsets, xml,
                             _signature(archive), strings_part)
