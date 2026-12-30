"""Read XLSX row visibility without extracting student data or changing the workbook."""
import json
import posixpath
import sys
import xml.etree.ElementTree as ET
from zipfile import ZipFile

NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'

def read_hidden_rows(filename):
    result = {}
    with ZipFile(filename) as archive:
        relationships = {item.attrib['Id']: item.attrib['Target']
                         for item in ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))}
        workbook = ET.fromstring(archive.read('xl/workbook.xml'))
        for sheet in workbook.findall('s:sheets/s:sheet', NS):
            target = relationships[sheet.attrib[REL_ID]]
            target = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
            root = ET.fromstring(archive.read(target))
            result[sheet.attrib['name']] = [int(row.attrib['r'])
                for row in root.findall('s:sheetData/s:row', NS)
                if row.attrib.get('hidden', '').lower() in ('1', 'true')]
    return result

if __name__ == '__main__':
    if len(sys.argv) != 2:
        raise SystemExit('Usage: readXlsxRowVisibility.py input.xlsx')
    print(json.dumps(read_hidden_rows(sys.argv[1])))
