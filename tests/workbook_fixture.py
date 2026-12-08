from io import BytesIO
import xml.etree.ElementTree as ET
import zipfile


def workbook(sheets):
    """Minimal OOXML fixture; not an application export implementation."""
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rn = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    pn = 'http://schemas.openxmlformats.org/package/2006/relationships'
    out = BytesIO()
    root = ET.Element('workbook', xmlns=ns)
    elements = ET.SubElement(root, 'sheets')
    rels = ET.Element('Relationships', xmlns=pn)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for index, (name, rows) in enumerate(sheets.items(), 1):
            ET.SubElement(elements, 'sheet', name=name, sheetId=str(index), **{f'{{{rn}}}id': f'rId{index}'})
            ET.SubElement(rels, 'Relationship', Id=f'rId{index}', Target=f'worksheets/sheet{index}.xml', Type=rn+'/worksheet')
            sheet = ET.Element('worksheet', xmlns=ns)
            sd = ET.SubElement(sheet, 'sheetData')
            for r, values in enumerate(rows, 1):
                re = ET.SubElement(sd, 'row', r=str(r))
                for c, value in enumerate(values, 1):
                    if value is None:
                        continue
                    ce = ET.SubElement(re, 'c', r=f'{chr(64+c)}{r}', t='inlineStr')
                    ET.SubElement(ET.SubElement(ce, 'is'), 't').text = str(value)
            z.writestr(f'xl/worksheets/sheet{index}.xml', ET.tostring(sheet))
        z.writestr('xl/workbook.xml', ET.tostring(root))
        z.writestr('xl/_rels/workbook.xml.rels', ET.tostring(rels))
    return out.getvalue()
