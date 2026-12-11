import pandas as pd
from io import BytesIO
from xml.sax.saxutils import escape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
COLS=['transaction_id','ae','country','tax_id','relationship','nature','direction','amount_inr','method']
KEYS=['transaction_id','ae','country','tax_id','relationship','nature','direction','method']
PROFILE={'name':'Aster Demo India Pvt Ltd','pan':'DEMO ONLY','address':'Bengaluru, India','tax_year':'2026-27'}
DEMO=[['T01','Aster US Inc','US','DEMO-US','Parent','Software services','Received',120000000,'TNMM'],['T02','Aster UK Ltd','GB','DEMO-UK','Group company','Support services','Received',20000000,'TNMM'],['T03','Aster SG Pte Ltd','SG','','Group company','Management services','Paid',6000000,'TNMM']]
def demo():
    books=pd.DataFrame(DEMO,columns=COLS); study=books.copy(); study.loc[1,'amount_inr']=19500000; study['source']='Sample TP study, page 1'; return books,study

def normalize(df):
    df=df.copy(); missing=set(COLS)-set(df.columns)
    if missing: raise ValueError('Missing columns: '+', '.join(sorted(missing)))
    for c in KEYS: df[c]=df[c].fillna('').astype(str).str.strip()
    df['amount_inr']=pd.to_numeric(df['amount_inr'],errors='coerce')
    return df

def reconcile(books,study):
    b,s=normalize(books),normalize(study); issues=[]
    def issue(level,ref,message): issues.append(dict(severity=level,reference=ref,finding=message))
    for label,df in [('Books',b),('Study',s)]:
        for i,r in df.iterrows():
            ref=f'{label} row {i+2}: {r.transaction_id}'
            for c in KEYS:
                if not r[c]: issue('Review',ref,f'Missing {c}')
            if pd.isna(r.amount_inr) or r.amount_inr<0 or r.amount_inr==float('inf'): issue('Critical',ref,'Invalid amount')
            if r.direction not in ['Paid','Received']: issue('Critical',ref,'Direction must be Paid or Received')
            if r.method not in ['CUP','RPM','CPM','PSM','TNMM','Other']: issue('Review',ref,'Method missing or unsupported')
        if df.transaction_id.duplicated().any(): issue('Critical',label,'Duplicate transaction IDs; reconciliation may be ambiguous')
    merged=b.merge(s,on='transaction_id',how='outer',suffixes=('_books','_study'),indicator=True)
    merged['difference_inr']=merged.amount_inr_books-merged.amount_inr_study
    for _,r in merged.iterrows():
        ref=str(r.transaction_id)
        if r['_merge']!='both': issue('Critical',ref,'Transaction missing from one source'); continue
        if pd.notna(r.difference_inr) and abs(r.difference_inr)>0.01: issue('Critical',ref,f'Books minus study: INR {r.difference_inr:,.2f}')
        for c in ['ae','country','direction','nature','method']:
            if str(r[c+'_books']).casefold()!=str(r[c+'_study']).casefold(): issue('Review',ref,f'{c} differs between sources')
    merged['_merge']=merged['_merge'].astype(str)
    return merged,pd.DataFrame(issues,columns=['severity','reference','finding'])

def aggregates(books):
    b=normalize(books); return b.groupby('direction',dropna=False)['amount_inr'].sum(min_count=1).reset_index()

def workbook(profile,books,study,merged,issues,review):
    out=BytesIO()
    with pd.ExcelWriter(out,engine='openpyxl') as w:
        sheets={'Scope':pd.DataFrame({'Note':['Draft working papers only; not official Form 48 or filing output.','Ordinary international transactions only. Parts D/E/F require separate professional completion.','Amounts in INR; books are user supplied, not independently audited.']}),'Part A draft':pd.DataFrame(list(profile.items()),columns=['Field','Value']),'Part B draft':aggregates(books),'Part C AE register':books[['ae','country','tax_id','relationship']].drop_duplicates(),'Part C transactions':books,'Study extracted':study,'Reconciliation':merged,'Exceptions':issues,'AI review':pd.DataFrame({'Review':[review]})}
        for name,df in sheets.items():
            safe=df.copy()
            for c in safe.columns: safe[c]=safe[c].map(lambda x: "'"+x if isinstance(x,str) and x.startswith(('=','+','-','@')) else x)
            safe.to_excel(w,sheet_name=name,index=False)
            ws=w.sheets[name]; ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
            for col in ws.columns: ws.column_dimensions[col[0].column_letter].width=min(65,max(15,max(len(str(c.value or '')) for c in col)+2))
    return out.getvalue()

def pdf_review(profile,issues,review):
    buf=BytesIO(); styles=getSampleStyleSheet(); flow=[Paragraph('TP Copilot | Draft professional review',styles['Title']),Paragraph(escape(str(profile.get('name',''))),styles['Heading2']),Paragraph('Not a statutory report or certification. Scope: ordinary international transactions only.',styles['Normal'])]
    for _,r in issues.iterrows(): flow.extend([Spacer(1,8),Paragraph(escape(f"{r.severity} | {r.reference}: {r.finding}"),styles['Normal'])])
    flow.append(Paragraph('AI review (unverified)',styles['Heading2']))
    for line in review.splitlines(): flow.append(Paragraph(escape(line),styles['Normal']))
    SimpleDocTemplate(buf).build(flow); return buf.getvalue()
