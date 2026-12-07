"""Print selected XLSX values/formulas; no spreadsheet authoring or recalculation."""
import argparse,json,sys
from xlsx_reader import read_workbook
if hasattr(sys.stdout,'reconfigure'):sys.stdout.reconfigure(encoding='utf-8')
p=argparse.ArgumentParser(description=__doc__)
p.add_argument('file');p.add_argument('--max-rows',type=int,default=20)
a=p.parse_args()
w=read_workbook(a.file)
print(json.dumps({'sheets':[{'name':s['name'],'row_count':len(s['rows']),'rows':s['rows'][:a.max_rows]} for s in w['sheets']]},ensure_ascii=False,indent=2))
