"""Reproduce only the accepted Snezhnaya case in .runtime; never overwrite reference files."""
from pathlib import Path
import subprocess,sys,argparse,json
from doctor import find_node
from xlsx_reader import read_workbook
if hasattr(sys.stdout,'reconfigure'):sys.stdout.reconfigure(encoding='utf-8')
ROOT=Path(__file__).resolve().parents[1]
p=argparse.ArgumentParser(description=__doc__);p.add_argument('--node');p.add_argument('--module-root');a=p.parse_args()
node=find_node(a.node)
if not node:raise SystemExit('Node.js >=22 required; install it or pass --node.')
runtime=ROOT/'.runtime/reproduction';runtime.mkdir(parents=True,exist_ok=True)
cmd=[node,str(ROOT/'tools/spreadsheets/build_snezhnaya.mjs')]
if a.module_root:cmd+=['--module-root',a.module_root]
r=subprocess.run(cmd,cwd=ROOT,capture_output=True,text=True,encoding='utf-8',errors='replace')
print(r.stdout);print(r.stderr,file=sys.stderr)
if r.returncode:raise SystemExit(r.returncode)
subprocess.run([sys.executable,str(ROOT/'tools/spreadsheets/package_snezhnaya.py')],cwd=ROOT,check=True)
out=runtime/'Расчёт затрат Снежная — без ШПДС.xlsx'
ref=ROOT/'cases/snezhnaya/reference/Расчёт затрат Снежная — без ШПДС.xlsx'
w=read_workbook(out);baseline=read_workbook(ref)
assert [s['name'] for s in w['sheets']]==['Оборудование','ПО']
for x,y in zip(w['sheets'],baseline['sheets']):
    xv={k:(c['value'],c['formula'],c['style']) for r in x['rows'] for k,c in r['cells'].items()}
    yv={k:(c['value'],c['formula'],c['style']) for r in y['rows'] for k,c in r['cells'].items()}
    assert xv==yv,'Reproduction differs from accepted values/formulas/styles: '+x['name']
print(json.dumps({'reproduction':'passed','output':str(out.relative_to(ROOT))},ensure_ascii=True))
