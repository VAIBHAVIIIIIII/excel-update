"""Read OOXML regardless of suffix; preserve original ZIP parts during writeback."""
import json
import re
import zipfile
import posixpath
import xml.etree.ElementTree as ET
from pathlib import Path

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def load(path, required):
    if not zipfile.is_zipfile(path):
        raise ValueError('Expected an OOXML workbook. Convert legacy binary .xls to .xlsx first.')
    with zipfile.ZipFile(path) as z:
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            strings = [''.join(t.text or '' for t in e.findall('.//s:t', NS))
                       for e in ET.fromstring(z.read('xl/sharedStrings.xml'))]
        relationships = {e.get('Id'): e.get('Target') for e in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        matches = []
        for sheet in ET.fromstring(z.read('xl/workbook.xml')).findall('s:sheets/s:sheet', NS):
            target = relationships[sheet.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')]
            part = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
            rows = []
            for row in ET.fromstring(z.read(part)).findall('s:sheetData/s:row', NS):
                values = {}
                formulas = set()
                for cell in row:
                    col = re.sub(r'\d+', '', cell.get('r'))
                    v = cell.find('s:v', NS)
                    if cell.find('s:f', NS) is not None:
                        formulas.add(col)
                    if cell.get('t') == 's':
                        val = strings[int(v.text)] if v is not None else ''
                    elif cell.get('t') == 'inlineStr':
                        val = ''.join(t.text or '' for t in cell.findall('.//s:t', NS))
                    else:
                        val = v.text if v is not None else ''
                    values[col] = val
                rows.append({'row': int(row.get('r')), 'values': values, 'formulas': sorted(formulas)})
            for i, row in enumerate(rows[:30]):
                headers = {str(v).strip().casefold(): c for c, v in row['values'].items()}
                if required <= headers.keys():
                    matches.append({'part': part, 'sheet': sheet.get('name'), 'headers': headers, 'rows': rows[i+1:]})
                    break
        if len(matches) != 1:
            raise ValueError(f'Expected exactly one matching data sheet, found {len(matches)}')
        return matches[0]

def splice(original, authored, part, addresses, output):
    """Retain every non-target XML byte; insert only numeric cells authored by JS."""
    with zipfile.ZipFile(original) as src, zipfile.ZipFile(authored) as stage:
        cells = {c.get('r'): c for c in ET.fromstring(stage.read('xl/worksheets/sheet1.xml')).findall('s:sheetData/s:row/s:c', NS)}
        xml = src.read(part).decode('utf-8')
        for address in addresses:
            v = cells[address].find('s:v', NS)
            if v is None or cells[address].find('s:f', NS) is not None:
                raise ValueError(f'Expected numeric authored cell: {address}')
            # Retain the original cell's style and all outside XML exactly.
            pattern = re.compile(r'<c\b(?=[^>]*\br="' + re.escape(address) + r'")[^>]*(?:/>|>.*?</c>)', re.S)
            def replace(match):
                attrs = match.group().split('>', 1)[0][2:].rstrip('/')
                attrs = re.sub(r'\s+t="[^"]*"', '', attrs)
                return '<c' + attrs + '><v>' + v.text + '</v></c>'
            xml, count = pattern.subn(replace, xml)
            if count != 1:
                raise ValueError(f'Target cell must exist exactly once: {address}')
        with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as dst:
            for info in src.infolist():
                dst.writestr(info, xml.encode() if info.filename == part else src.read(info.filename))

if __name__ == '__main__':
    import sys
    request = json.loads(sys.stdin.read())
    if request['action'] == 'read':
        print(json.dumps(load(request['file'], set(request['required'])), ensure_ascii=False))
    elif request['action'] == 'splice':
        splice(**{k: v for k, v in request.items() if k != 'action'})
