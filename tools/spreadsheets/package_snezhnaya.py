"""Keep the original two-sheet presentation while packaging Artifact Tool calculations."""
from pathlib import Path
from copy import deepcopy
import json,re,zipfile,xml.etree.ElementTree as ET

root=Path(__file__).resolve().parents[2]
template=root/'cases/snezhnaya/source/Расчёт затрат Снежная - эталон сотрудника.xlsx'
stage=root/'.runtime/reproduction/stage.xlsx'
output=root/'.runtime/reproduction/Расчёт затрат Снежная — без ШПДС.xlsx'
data=json.loads((root/'cases/snezhnaya/input.json').read_text(encoding='utf-8'))
S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
N={'s':S}
def tag(name):return '{'+S+'}'+name
def tree(b):return ET.fromstring(b)
def serialize(t,reference=b''):
    for p,u in re.findall(rb'xmlns(?::([\w]+))?="([^"]+)"',reference):
        try:ET.register_namespace(p.decode(),u.decode())
        except ValueError:pass
    ET.register_namespace('',S)
    b=ET.tostring(t,encoding='utf-8',xml_declaration=True)
    # Compatibility attributes can refer to namespace prefixes only through values.
    head=b[:b.find(b'>',b.find(b'?>')+2)+1]
    additions=[]
    for p,u in re.findall(rb'xmlns:([\w]+)="([^"]+)"',reference):
        if b'xmlns:'+p+b'=' not in head:additions.append(b' xmlns:'+p+b'="'+u+b'"')
    if additions:
        pos=b.find(b'>',b.find(b'?>')+2)
        b=b[:pos]+b''.join(additions)+b[pos:]
    return b

with zipfile.ZipFile(template) as z:original={name:z.read(name) for name in z.namelist()}
with zipfile.ZipFile(stage) as z:parts={name:z.read(name) for name in z.namelist()}

# Preserve every original style index; append styles used by supplementary sheets.
a=tree(original['xl/styles.xml']);b=tree(parts['xl/styles.xml'])
style_order=['numFmts','fonts','fills','borders','cellStyleXfs','cellXfs','cellStyles','dxfs','tableStyles','colors','extLst']
def ensure(parent,name):
    el=parent.find('s:'+name,N)
    if el is None:
        el=ET.Element(tag(name));rank=style_order.index(name)
        at=next((i for i,c in enumerate(parent) if c.tag.split('}')[-1] in style_order and style_order.index(c.tag.split('}')[-1])>rank),len(parent))
        parent.insert(at,el)
    return el
num=ensure(a,'numFmts');formats={c.attrib['formatCode']:int(c.attrib['numFmtId']) for c in num}
next_fmt=max([163]+[int(c.attrib['numFmtId']) for c in num])+1
num_map={}
for c in b.findall('s:numFmts/s:numFmt',N):
    old=int(c.attrib['numFmtId']);code=c.attrib['formatCode']
    if code not in formats:
        formats[code]=next_fmt;next_fmt+=1
        add=deepcopy(c);add.set('numFmtId',str(formats[code]));num.append(add)
    num_map[old]=formats[code]
num.set('count',str(len(num)))
offsets={}
for name in ['fonts','fills','borders']:
    dest=ensure(a,name);offsets[name]=len(dest)
    for c in b.findall('s:'+name+'/*',N):dest.append(deepcopy(c))
    dest.set('count',str(len(dest)))
def remap_xf(c,style_offset=0):
    c=deepcopy(c)
    for key,collection in [('fontId','fonts'),('fillId','fills'),('borderId','borders')]:
        if key in c.attrib:c.set(key,str(int(c.attrib[key])+offsets[collection]))
    if 'numFmtId' in c.attrib:c.set('numFmtId',str(num_map.get(int(c.attrib['numFmtId']),int(c.attrib['numFmtId']))))
    if 'xfId' in c.attrib:c.set('xfId',str(int(c.attrib['xfId'])+style_offset))
    return c
sx=ensure(a,'cellStyleXfs');sx_offset=len(sx)
for c in b.findall('s:cellStyleXfs/s:xf',N):sx.append(remap_xf(c))
sx.set('count',str(len(sx)))
xf=ensure(a,'cellXfs');xf_offset=len(xf)
for c in b.findall('s:cellXfs/s:xf',N):xf.append(remap_xf(c,sx_offset))
xf.set('count',str(len(xf)))
dx=ensure(a,'dxfs');dx_offset=len(dx)
for c in b.findall('s:dxfs/*',N):dx.append(deepcopy(c))
dx.set('count',str(len(dx)))
parts['xl/styles.xml']=serialize(a,original['xl/styles.xml'])

# Original shared-string indices remain valid for the unchanged ПО worksheet.
sst=tree(original['xl/sharedStrings.xml']);sst_offset=len(sst)
stage_sst=tree(parts['xl/sharedStrings.xml']) if 'xl/sharedStrings.xml' in parts else ET.Element(tag('sst'))
for si in stage_sst:sst.append(deepcopy(si))
sst.set('uniqueCount',str(len(sst)));sst.set('count',str(len(sst)))
parts['xl/sharedStrings.xml']=serialize(sst,original['xl/sharedStrings.xml'])

for name,content in list(parts.items()):
    if not re.fullmatch(r'xl/worksheets/sheet\d+\.xml',name):continue
    t=tree(content)
    for c in t.findall('.//s:c',N):
        if 's' in c.attrib:c.set('s',str(int(c.attrib['s'])+xf_offset))
        if c.attrib.get('t')=='s':
            v=c.find('s:v',N)
            if v is not None:v.text=str(int(v.text)+sst_offset)
    for el in t.iter():
        if el.tag in [tag('row'),tag('col')]:
            key='s' if el.tag==tag('row') else 'style'
            if key in el.attrib:el.set(key,str(int(el.attrib[key])+xf_offset))
        if 'dxfId' in el.attrib:el.set('dxfId',str(int(el.attrib['dxfId'])+dx_offset))
    parts[name]=serialize(t,content)

# Restore the employee's original first-sheet styles around Artifact Tool calculations.
t=tree(original['xl/worksheets/sheet1.xml']);sd=t.find('s:sheetData',N)
source_rows={int(r.get('r')):deepcopy(r) for r in sd}
cache_tree=tree(parts['xl/worksheets/sheet1.xml']);cache={c.get('r'):c for c in cache_tree.findall('.//s:sheetData/s:row/s:c',N)}
for row in list(sd):sd.remove(row)
by_original={r['original_row']:r for r in data['rows']}
for old_n,source_row in source_rows.items():
 if 75<=old_n<=93:continue
 n=old_n-19 if old_n>=94 else old_n
 row=deepcopy(source_row);row.set('r',str(n))
 for c in row:c.set('r',re.sub(r'\d+',str(n),c.get('r')))
 authored=by_original.get(old_n)
 if authored:
  for col,value in zip('ABCDEF',authored['values']):
   c=row.find(f's:c[@r="{col}{n}"]',N)
   if c is None:c=ET.SubElement(row,tag('c'),{'r':f'{col}{n}'})
   for child in list(c):c.remove(child)
   c.attrib.pop('t',None)
   formula=authored['formulas'].get(col)
   if formula:
    ET.SubElement(c,tag('f')).text=formula
    staged=cache.get(f'{col}{n}')
    if staged is not None:
     if staged.get('t')=='str':c.set('t','str')
     v=staged.find('s:v',N)
     if v is not None:c.append(deepcopy(v))
   elif value is not None:
    if isinstance(value,(int,float)):ET.SubElement(c,tag('v')).text=str(value)
    else:
     c.set('t','inlineStr');txt=ET.SubElement(ET.SubElement(c,tag('is')),tag('t'));txt.text=str(value)
     if str(value).strip()!=str(value):txt.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
 sd.append(row)
t.find('s:dimension',N).set('ref','A1:F92')
view=t.find('s:sheetViews/s:sheetView',N)
if view is not None:
 view.set('topLeftCell','A1')
 for sel in view.findall('s:selection',N):sel.set('activeCell','A1');sel.set('sqref','A1')
parts['xl/worksheets/sheet1.xml']=serialize(t,original['xl/worksheets/sheet1.xml'])
parts['xl/worksheets/sheet2.xml']=original['xl/worksheets/sheet2.xml']
parts['xl/theme/theme1.xml']=original['xl/theme/theme1.xml']

# Force native recalculation after future quantity edits; discard stale chains.
wb=tree(parts['xl/workbook.xml']);cp=wb.find('s:calcPr',N)
if cp is None:cp=ET.SubElement(wb,tag('calcPr'))
cp.set('calcMode','autoNoTable');cp.set('fullCalcOnLoad','1');cp.set('forceFullCalc','1');cp.set('iterate','1');cp.set('iterateCount','100');cp.set('iterateDelta','0.001')
parts['xl/workbook.xml']=serialize(wb,parts['xl/workbook.xml'])
for name in list(parts):
    if name.endswith('calcChain.xml'):del parts[name]
for name in ['xl/_rels/workbook.xml.rels','[Content_Types].xml']:
    tr=tree(parts[name])
    for el in list(tr):
        if any('calcChain' in v for v in el.attrib.values()):tr.remove(el)
    ET.register_namespace('',tr.tag.split('}')[0].lstrip('{'))
    parts[name]=ET.tostring(tr,encoding='utf-8',xml_declaration=True)
output.parent.mkdir(parents=True,exist_ok=True)
with zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as z:
    for name,content in parts.items():z.writestr(name,content)
print(json.dumps({'output':str(output),'equipment_rows':92,'po_byte_identical':parts['xl/worksheets/sheet2.xml']==original['xl/worksheets/sheet2.xml']},ensure_ascii=True))
