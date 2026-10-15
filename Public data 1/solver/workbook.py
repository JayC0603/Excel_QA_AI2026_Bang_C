import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


def column_number(name):
    result = 0
    for char in name:
        result = result * 26 + ord(char) - 64
    return result


def coordinates(address):
    match = re.fullmatch(r'([A-Z]+)([1-9][0-9]*)', address.upper())
    if not match:
        raise ValueError(f'Invalid cell: {address}')
    return int(match[2]), column_number(match[1])


class Workbook:
    """Read OOXML directly; preserve coordinates, merges, styles and cached values."""

    def __init__(self, path):
        self.sheets = {}
        self.metadata = {}
        with zipfile.ZipFile(Path(path)) as archive:
            strings = []
            if 'xl/sharedStrings.xml' in archive.namelist():
                strings = [''.join(t.text or '' for t in item.findall('.//m:t', NS))
                           for item in ET.fromstring(archive.read('xl/sharedStrings.xml')).findall('m:si', NS)]
            book = ET.fromstring(archive.read('xl/workbook.xml'))
            props = book.find('m:workbookPr', NS)
            self.date1904 = props is not None and props.get('date1904') in ('1', 'true')
            rels = ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
            targets = {r.get('Id'): r.get('Target') for r in rels}
            styles = archive.read('xl/styles.xml').decode('utf-8') if 'xl/styles.xml' in archive.namelist() else ''
            self.styles = styles
            self.number_formats = {}
            self.style_formats = {}
            if styles:
                style_root=ET.fromstring(styles)
                self.number_formats={int(n.get('numFmtId')):n.get('formatCode') for n in style_root.findall('m:numFmts/m:numFmt',NS)}
                self.style_formats={str(i):int(n.get('numFmtId','0')) for i,n in enumerate(style_root.findall('m:cellXfs/m:xf',NS))}
            for sheet in book.findall('m:sheets/m:sheet', NS):
                relation = sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
                target = targets[relation]
                target = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
                root = ET.fromstring(archive.read(target))
                cells, formulas, cell_styles, cell_types = {}, {}, {}, {}
                for cell in root.findall('m:sheetData/m:row/m:c', NS):
                    address, kind = cell.get('r'), cell.get('t')
                    coordinates(address)
                    if kind: cell_types[address] = kind
                    node = cell.find('m:v', NS)
                    value = node.text if node is not None else None
                    if kind == 'inlineStr':
                        value = ''.join(t.text or '' for t in cell.findall('.//m:t', NS))
                    elif kind == 's' and value is not None:
                        value = strings[int(value)]
                    elif kind == 'b' and value is not None:
                        value = value == '1'
                    elif kind not in ('str', 'e', 'd') and value is not None:
                        value = float(value) if any(c in value.lower() for c in '.e') else int(value)
                    if value is not None:
                        cells[address] = value
                    formula = cell.find('m:f', NS)
                    if formula is not None:
                        formulas[address] = formula.text
                    if cell.get('s'):
                        cell_styles[address] = cell.get('s')
                name = sheet.get('name')
                self.sheets[name] = cells
                self.metadata[name] = {
                    'merges': [m.get('ref') for m in root.findall('m:mergeCells/m:mergeCell', NS)],
                    'formulas': formulas, 'styles': cell_styles, 'types': cell_types,
                    'state': sheet.get('state','visible'),
                    'hidden_rows': [r.get('r') for r in root.findall('m:sheetData/m:row',NS) if r.get('hidden')=='1'],
                    'hidden_columns': [dict(c.attrib) for c in root.findall('m:cols/m:col',NS) if c.get('hidden')=='1'],
                }
        from .preprocess import prepare_workbook
        prepare_workbook(self)

    def value(self, sheet, cell):
        coordinates(cell)
        if sheet not in self.sheets or cell.upper() not in self.sheets[sheet]:
            raise ValueError(f'Missing cell {sheet}!{cell}')
        value = self.sheets[sheet][cell.upper()]
        if self.metadata[sheet].get('types',{}).get(cell.upper())=='e':
            raise ValueError(f'Excel error in {sheet}!{cell}')
        if value is None or (isinstance(value,str) and value in ('','-','..','...','N/A','NA')):
            raise ValueError(f'Missing value marker in {sheet}!{cell}')
        return value

    def render(self):
        import json
        chunks = [f'Excel date1904={self.date1904}. Numeric dates may be Excel serial days.']
        for name, cells in self.sheets.items():
            chunks.append('SHEET ' + json.dumps(name, ensure_ascii=False))
            chunks.append('MERGED RANGES: ' + ', '.join(self.metadata[name]['merges']))
            if hasattr(self,'preprocessed'):
                context=self.preprocessed['sheets'][name]
                chunks.append('PREPROCESS CONTEXT (header/section candidates are hints, verify against cells): '+json.dumps({k:context[k] for k in ('column_headers','repeated_row_labels','percent_text_cells','native_percent_fraction_cells','date_style_cells','warnings','sheet_state')},ensure_ascii=False))
            rows = {}
            for address, value in cells.items():
                row, col = coordinates(address)
                rows.setdefault(row, []).append((col, address, value))
            for row in sorted(rows):
                chunks.append(' | '.join(f'{address}={json.dumps(value, ensure_ascii=False)}'
                                         for _, address, value in sorted(rows[row])))
            missing = [a for a in self.metadata[name]['formulas'] if a not in cells]
            if missing:
                chunks.append('FORMULAS WITHOUT CACHED RESULTS: ' + ', '.join(missing))
        return '\n'.join(chunks)
