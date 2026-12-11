from engine import *
b,s=demo(); m,i=reconcile(b,s)
assert m.loc[m.transaction_id=='T02','difference_inr'].iloc[0]==500000
assert (i.severity=='Critical').sum()==1
assert any('tax_id' in x for x in i.finding)
assert workbook(PROFILE,b,s,m,i,'Test').startswith(b'PK')
assert pdf_review(PROFILE,i,'Test').startswith(b'%PDF')
print('PASS: demo reconciliation, missing fields, Excel and PDF exports')
from form48 import prepare_inputs, make_sections, pdf_form, excel_form
import openpyxl, fitz
from io import BytesIO
a,t=prepare_inputs(b,True)
sections=make_sections(PROFILE,a,t,dict(deemed='No',sdt='No',apa='No'))
raw=excel_form(PROFILE,sections); x=openpyxl.load_workbook(BytesIO(raw),data_only=True)
assert x.sheetnames==['Part A','Part B','Part C','Part D','Part E','Part F']
assert x['Part B']['A8'].value==140000000 and x['Part B']['B8'].value==6000000
assert any(v=='T-1AE-1' for row in x['Part C'].values for v in row)
with fitz.open(stream=pdf_form(PROFILE,sections),filetype='pdf') as doc:
    text=' '.join(p.get_text() for p in doc)
    assert 'FORM NO. 48' in text and '140,000,000' in text and '6,000,000' in text and 'Certification' in text
print('PASS: Form 48 PDF, six-part Excel, linked IDs and cached aggregates')
