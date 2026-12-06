from dataclasses import dataclass
from typing import Dict
import io
import re
import zipfile
import zlib
import xml.etree.ElementTree as ET
from . import rules

MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
PKG = '{http://schemas.openxmlformats.org/package/2006/relationships}'
ZIP_ERRORS = (zipfile.BadZipFile, zlib.error, EOFError, OSError, NotImplementedError, RuntimeError, ValueError)

class InputError(Exception):
    def __init__(self, file, message):
        self.file, self.message = file, message
        super().__init__(message)

@dataclass(frozen=True)
class Cell:
    kind: str
    text: str

@dataclass
class Sheet:
    name: str
    rows: Dict[int, Dict[int, Cell]]

def read_workbook(file, stream):
    try:
        data = stream.read(rules.MAX_FILE_BYTES + 1)
    except OSError:
        raise InputError(file, 'cannot read the file')
    if len(data) > rules.MAX_FILE_BYTES:
        raise InputError(file, 'the file is larger than 32 MB')
    try:
        archive = zipfile.ZipFile(io.BytesIO(data))
    except ZIP_ERRORS:
        raise InputError(file, 'the file is not an .xlsx workbook (not a zip package)')
    def part(name):
        try:
            with archive.open(name) as source:
                raw = source.read(rules.MAX_PART_BYTES + 1)
        except KeyError:
            raise InputError(file, 'the workbook has no part ' + name)
        except ZIP_ERRORS:
            raise InputError(file, 'the zip package is damaged (%s)' % name)
        if len(raw) > rules.MAX_PART_BYTES:
            raise InputError(file, 'part %s is larger than 64 MB' % name)
        try:
            text = raw.decode('utf-8')
        except UnicodeDecodeError:
            raise InputError(file, 'part %s is not UTF-8' % name)
        if '<!' in text:
            raise InputError(file, 'part %s contains <!; DOCTYPE, ENTITY, comment and CDATA sections are not read' % name)
        try:
            parser = ET.XMLParser()
            parser.feed(text)
            return parser.close()
        except ET.ParseError as exc:
            raise InputError(file, 'part %s is not well-formed XML (line %d)' % (name, exc.position[0]))
    def string(node):
        if node is None:
            return ''
        bits = []
        for child in node:
            if child.tag == MAIN + 't':
                bits.append(child.text or '')
            elif child.tag == MAIN + 'r':
                t = child.find(MAIN + 't')
                if t is not None:
                    bits.append(t.text or '')
        return ''.join(bits)
    with archive:
        root = part('xl/workbook.xml')
        first = root.find(MAIN + 'sheets/' + MAIN + 'sheet') if root.tag == MAIN + 'workbook' else None
        if first is None:
            raise InputError(file, 'xl/workbook.xml lists no sheet')
        rid = first.get(REL)
        relationships = part('xl/_rels/workbook.xml.rels')
        target = None
        for rel in relationships.findall(PKG + 'Relationship'):
            if rid is not None and rel.get('Id') == rid:
                target = rel.get('Target', '')
        if target is None:
            raise InputError(file, 'the first sheet has no relationship in xl/_rels/workbook.xml.rels')
        match = re.fullmatch(rules.SHEET_TARGET, target)
        if not match:
            raise InputError(file, "the first sheet's part %s is not a worksheet part this tool reads" % rules.show(target))
        sheet_part = 'xl/worksheets/' + match.group(1)
        strings = []
        if 'xl/sharedStrings.xml' in archive.namelist():
            strings = [string(si) for si in part('xl/sharedStrings.xml').findall(MAIN + 'si')]
        root = part(sheet_part)
        rows = {}  # type: Dict[int, Dict[int, Cell]]
        seen = set()
        for cell in root.iter(MAIN + 'c'):
            ref = cell.get('r', '')
            m = re.fullmatch(rules.CELL_REF, ref)
            if not m:
                raise InputError(file, 'a cell in %s has the reference %s' % (sheet_part, rules.show(ref)))
            if ref in seen:
                raise InputError(file, 'cell %s appears twice' % ref)
            seen.add(ref)
            typ = cell.get('t', 'n')
            if typ == 'inlineStr':
                value, kind = string(cell.find(MAIN + 'is')), 'text'
            else:
                v = cell.find(MAIN + 'v')
                value = v.text if v is not None and v.text else ''
                if not value:
                    continue
                if typ == 's':
                    if not re.fullmatch(rules.SHARED_INDEX, value) or int(value) >= len(strings):
                        raise InputError(file, 'cell %s names shared string %s, which does not exist' % (ref, rules.show(value)))
                    value, kind = strings[int(value)], 'text'
                elif typ == 'n':
                    kind = 'number'
                elif typ == 'str':
                    kind = 'text'
                elif typ in ('b', 'e', 'd'):
                    kind = 'other'
                else:
                    raise InputError(file, 'cell %s has the type %s, which this tool does not read' % (ref, rules.show(typ)))
            if value:
                col = 0
                for char in m.group(1):
                    col = col * 26 + ord(char) - 64
                rows.setdefault(int(m.group(2)), {})[col] = Cell(kind, value)
        return Sheet(first.get('name', ''), rows)
