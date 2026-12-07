"""Read cached XLSX values, formulas and original cell styles without editing files."""
from pathlib import PurePosixPath
import zipfile, posixpath, xml.etree.ElementTree as ET
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
N={'s':S}
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
def read_workbook(filename):
    with zipfile.ZipFile(filename) as z:
        bad=z.testzip()
        if bad:raise ValueError('Bad ZIP member: '+bad)
        parts={p:z.read(p) for p in z.namelist()}
    strings=[]
    if 'xl/sharedStrings.xml' in parts:
        strings=[''.join(si.itertext()) for si in ET.fromstring(parts['xl/sharedStrings.xml'])]
    rels={r.get('Id'):r.get('Target') for r in ET.fromstring(parts['xl/_rels/workbook.xml.rels'])}
    sheets=[]
    for sh in ET.fromstring(parts['xl/workbook.xml']).find('s:sheets',N):
        target=rels[sh.get('{'+R+'}id')]
        member=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
        if member.startswith('../'):raise ValueError('Invalid worksheet path')
        tree=ET.fromstring(parts[member]);rows=[]
        for row in tree.findall('s:sheetData/s:row',N):
            cells={}
            for cell in row:
                raw=cell.find('s:v',N);v=raw.text if raw is not None else None
                typ=cell.get('t')
                if typ=='s' and v is not None:v=strings[int(v)]
                elif typ=='inlineStr':v=''.join(cell.find('s:is',N).itertext())
                elif v is not None and typ not in ('str','e','b'):
                    try:v=float(v)
                    except ValueError:pass
                cells[cell.get('r')]={'value':v,'formula':cell.findtext('s:f',default=None,namespaces=N),'style':cell.get('s'),'type':typ}
            if cells:rows.append({'row':int(row.get('r')),'cells':cells})
        sheets.append({'name':sh.get('name'),'rows':rows,'member':member})
    return {'sheets':sheets,'parts':parts}
