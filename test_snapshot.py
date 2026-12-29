import json, collections, decimal
from pathlib import Path
from openpyxl import load_workbook
base=Path(__file__).parent
expected=json.loads((base/'Native_Excel_Validation.json').read_text())['baseline']
w=load_workbook(base/'Excel_Power_Query_Connected.xlsx',read_only=True,data_only=True)
raw=[r for r in w['Raw Sales'].iter_rows(min_row=7,values_only=True) if r[0] is not None]
clean=[r for r in w['Clean Sales'].iter_rows(min_row=7,values_only=True) if r[0] is not None]
log=[r for r in w['Quality Log'].iter_rows(min_row=7,values_only=True) if r[0] is not None]
counts=collections.Counter(r[2] for r in log)
assert (len(raw),len(clean),len(log))==(expected['raw_rows'],expected['accepted'],expected['raw_rows'])
for k,v in [('Accepted','accepted'),('Duplicate','duplicates'),('Excluded','cancelled'),('Review','review')]: assert counts[k]==expected[v], (k,counts)
assert len({r[0] for r in clean})==expected['accepted']
assert round(sum(r[12] for r in clean),2)==expected['net_sales']
assert round(sum(r[13] for r in clean),2)==expected['return_value']
assert not w._external_links
print('PASS: native workbook cached baseline rows, unique IDs, row decisions, net sales and return value. Native Excel refresh not rerun.')
