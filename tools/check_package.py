"""Verify portable reference assets and the accepted two-sheet financial result."""
from pathlib import Path
from decimal import Decimal
import json,hashlib,re,sys,xml.etree.ElementTree as ET
from xlsx_reader import read_workbook,N
if hasattr(sys.stdout,'reconfigure'):sys.stdout.reconfigure(encoding='utf-8')
ROOT=Path(__file__).resolve().parents[1]
checks={}
manifest=json.loads((ROOT/'manifest.json').read_text(encoding='utf-8'))
for asset in manifest['assets']:
    f=(ROOT/asset['path']).resolve()
    assert f.is_relative_to(ROOT),'Asset outside package'
    assert f.is_file(),asset['path']
    assert hashlib.sha256(f.read_bytes()).hexdigest()==asset['sha256'],'Changed reference asset: '+asset['path']
checks['reference_hashes']=len(manifest['assets'])
policy=json.loads((ROOT/'results/asu-tp-department/engineering_policy.json').read_text(encoding='utf-8'))
assert (ROOT/policy['new_reference']['path']).is_file()
assert (ROOT/policy['accepted_reference']['path']).is_file()
for rel in ['AGENTS.md','START.md','README.md','agents/coordinator.md','agents/junior.md','agents/senior.md','agents/workflow.md','profiles/default.json']:
    assert (ROOT/rel).is_file(),rel
for f in ROOT.rglob('*'):
    if any(part in ('.git','.runtime','.venv','node_modules','work','outputs','__pycache__') for part in f.relative_to(ROOT).parts):continue
    assert not f.is_symlink(),'Unexpected symlink: '+str(f.relative_to(ROOT))
    assert f.name!='.env' and not (f.name.startswith('.env.') and f.name!='.env.example'),'Secret environment file included'
    if f.suffix=='.json':json.loads(f.read_text(encoding='utf-8'))
w=read_workbook(ROOT/policy['accepted_reference']['path'])
assert [s['name'] for s in w['sheets']]==['Оборудование','ПО']
eq=w['sheets'][0];po=w['sheets'][1]
flat={key:cell for row in eq['rows'] for key,cell in row['cells'].items()}
assert not any('ШПДС' in str(c['value']) for c in flat.values())
tops=[]
for row in eq['rows']:
    n=row['row'];a=row['cells'].get('A'+str(n),{}).get('value')
    if str(a).isdigit() and n>1:tops.append((int(a),row['cells'].get('F'+str(n),{}).get('value')))
assert [n for n,v in tops]==list(range(1,12))
sum_top=sum(Decimal(str(v)) for n,v in tops)
assert sum_top==Decimal('21956500')
assert Decimal(str(flat['F92']['value']))==sum_top
poflat={key:cell for row in po['rows'] for key,cell in row['cells'].items()}
software=Decimal(str(poflat['G23']['value']))
assert abs(software-Decimal('12762405.44'))<Decimal('.005')
assert abs(sum_top+software-Decimal('34718905.44'))<Decimal('.005')
for s in w['sheets']:
    assert all(c['type']!='e' for row in s['rows'] for c in row['cells'].values()),s['name']
source=read_workbook(ROOT/policy['new_reference']['path'])
assert w['parts'][po['member']]==source['parts'][source['sheets'][1]['member']],'Software XML changed'
checks.update({'sheets':['Оборудование','ПО'],'sections':len(tops),'hardware':float(sum_top),'software':float(software),'total':float(sum_top+software),'no_SHPDS':True,'software_byte_identical':True,'status':'passed'})
print(json.dumps(checks,ensure_ascii=False,indent=2))
