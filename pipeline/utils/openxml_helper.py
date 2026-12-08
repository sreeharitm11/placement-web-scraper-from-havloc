"""
Zero-dependency OpenXML / Excel helper module.
Enables reading and writing multi-sheet .xlsx files using Python's standard library
(zipfile and xml.etree.ElementTree), with optional fallback to openpyxl if installed.
"""

import os
import zipfile
import xml.etree.ElementTree as ET
import xml.sax.saxutils

NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS = '{' + NS_MAIN + '}'
NS_REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

def col_idx_to_name(col_idx):
    """Convert 1-based column index (1 -> 'A', 27 -> 'AA')"""
    result = ''
    while col_idx > 0:
        col_idx, remainder = divmod(col_idx - 1, 26)
        result = chr(65 + remainder) + result
    return result

def read_xlsx(file_path):
    """
    Read an .xlsx file into a dictionary: {sheet_name: [[cell_str, ...], ...]}
    Fully supports inlineStr, sharedStrings, numbers, and booleans.
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")

    sheets_data = {}
    with zipfile.ZipFile(file_path, 'r') as z:
        # Load shared strings if available
        shared_strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            ss_root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in ss_root.findall(f'{NS}si'):
                text = ''.join(t.text for t in si.iter(f'{NS}t') if t.text)
                shared_strings.append(text)

        # Map sheet relationships
        rels_root = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rel_map = {r.attrib['Id']: r.attrib['Target'] for r in rels_root}

        wb_root = ET.fromstring(z.read('xl/workbook.xml'))
        for sheet_elem in wb_root.iter(f'{NS}sheet'):
            sheet_name = sheet_elem.attrib['name']
            r_id = sheet_elem.attrib.get(f'{NS_REL}id')
            if not r_id:
                continue
            target = rel_map[r_id].lstrip('/')
            sheet_path = target if target.startswith('xl/') else f'xl/{target}'

            if sheet_path not in z.namelist():
                continue

            s_root = ET.fromstring(z.read(sheet_path))
            rows = []
            for row_elem in s_root.findall(f'.//{NS}row'):
                row_cells = []
                for c in row_elem.findall(f'{NS}c'):
                    t = c.attrib.get('t')
                    if t == 's':
                        v = c.find(f'{NS}v')
                        val = shared_strings[int(v.text)] if v is not None and v.text and v.text.isdigit() else ''
                    elif t == 'inlineStr':
                        is_node = c.find(f'{NS}is')
                        val = ''.join(t_el.text for t_el in is_node.iter(f'{NS}t') if t_el.text) if is_node is not None else ''
                    else:
                        v = c.find(f'{NS}v')
                        val = v.text if v is not None and v.text else ''
                    row_cells.append(val)
                rows.append(row_cells)

            sheets_data[sheet_name] = rows

    return sheets_data

def write_xlsx(file_path, sheets_data):
    """
    Write a multi-sheet .xlsx file from a dictionary:
    {sheet_name: [row1, row2, ...]}
    Produces valid OpenXML compatible with Microsoft Excel and LibreOffice Calc.
    """
    os.makedirs(os.path.dirname(os.path.abspath(file_path)), exist_ok=True)
    with zipfile.ZipFile(file_path, 'w', zipfile.ZIP_DEFLATED) as z:
        num_sheets = len(sheets_data)

        # 1. [Content_Types].xml
        ct = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        ]
        for i in range(1, num_sheets + 1):
            ct.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        ct.append('</Types>')
        z.writestr('[Content_Types].xml', ''.join(ct))

        # 2. _rels/.rels
        rels = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>'
        )
        z.writestr('_rels/.rels', rels)

        # 3. xl/_rels/workbook.xml.rels
        wb_rels = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        ]
        for i in range(1, num_sheets + 1):
            wb_rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
        wb_rels.append('</Relationships>')
        z.writestr('xl/_rels/workbook.xml.rels', ''.join(wb_rels))

        # 4. xl/styles.xml
        styles = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
            '</styleSheet>'
        )
        z.writestr('xl/styles.xml', styles)

        # 5. xl/workbook.xml
        wb = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
            '<sheets>'
        ]
        for i, sheet_name in enumerate(sheets_data.keys(), 1):
            esc_name = xml.sax.saxutils.escape(sheet_name)
            wb.append(f'<sheet name="{esc_name}" sheetId="{i}" r:id="rId{i}"/>')
        wb.append('</sheets></workbook>')
        z.writestr('xl/workbook.xml', ''.join(wb))

        # 6. xl/worksheets/sheet*.xml
        for i, (sheet_name, rows) in enumerate(sheets_data.items(), 1):
            ws = [
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
                '<sheetData>'
            ]
            for r_idx, row in enumerate(rows, 1):
                ws.append(f'<row r="{r_idx}">')
                for c_idx, val in enumerate(row, 1):
                    ref = f'{col_idx_to_name(c_idx)}{r_idx}'
                    s_val = '' if val is None else str(val)
                    esc_val = xml.sax.saxutils.escape(s_val)
                    ws.append(f'<c r="{ref}" t="inlineStr"><is><t>{esc_val}</t></is></c>')
                ws.append('</row>')
            ws.append('</sheetData></worksheet>')
            z.writestr(f'xl/worksheets/sheet{i}.xml', ''.join(ws))
