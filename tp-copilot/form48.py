"""Draft Form 48 renderer. No filing schema or statutory certification."""
from io import BytesIO
from math import isfinite
from xml.sax.saxutils import escape
import pandas as pd
import xlsxwriter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether

SOURCE = 'https://indiacode.ecourtsindia.com/income-tax-forms/48-2026.pdf'
TITLE = 'FORM NO. 48'
SUBTITLE = 'Report from an accountant under section 172 of the Income-tax Act, 2025 | See rule 85'
NOTICE = 'DRAFT / UNSIGNED - educational prototype. Selected ordinary international transactions only. Not a filing-ready statutory report.'
PENDING = 'Pending review'

def val(x):
    return '' if x is None or pd.isna(x) else str(x).strip()

def amount(x):
    try:
        f=float(x)
        return f if isfinite(f) and f>=0 else None
    except (TypeError,ValueError): return None

def show(x):
    return x if x not in (None,'') else PENDING

def suggest_type(nature,direction):
    n=str(nature).lower().strip()
    if n=='software services' and direction=='Received': return '14(f)(i) - Software development services (confirm)'
    if n=='support services' and direction=='Received': return '14(m) - Other services: support (confirm)'
    if n=='management services' and direction=='Paid': return '15(m) - Other services: management (confirm)'
    return ''

def prepare_inputs(books, demo_mode=False):
    aes=[]; tx=[]; ids={}
    for _,r in books.iterrows():
        k=(val(r.ae),val(r.country))
        if k not in ids:
            aid=f'AE-{len(ids)+1}'; ids[k]=aid
            aes.append({'AE ID':aid,'Name':k[0],'Address':'','Country':k[1],'PAN / TIN':val(r.tax_id),'Relationship (section 162(1))':val(r.relationship)+' (clause pending)' if val(r.relationship) else ''})
        aid=ids[k]
        tx.append({'Input ID':val(r.transaction_id),'Form transaction ID':f'T-{len(tx)+1}{aid}','AE ID':aid,'Nature':val(r.nature),'Note 6 type':suggest_type(r.nature,r.direction),'Note 7 additional information':'','Direction':val(r.direction),'Books amount (INR)':amount(r.amount_inr),'Method':val(r.method),'ALP (INR)':None,'Adjustment (INR)':None,'Part E evidence / details':''})
    if demo_mode:
        addresses={'Aster US Inc':'Fictional address, United States','Aster UK Ltd':'Fictional address, United Kingdom','Aster SG Pte Ltd':'Fictional address, Singapore'}
        for a in aes: a['Address']=addresses.get(a['Name'],'')
        for t in tx:
            # These are suggestions only, not independent ALP conclusions.
            if t['Note 6 type']: t['Note 7 additional information']='No specific Note 7 disclosure for suggested service category; confirm.'
            if t['Input ID']=='T01' and t['Nature']=='Software services' and t['Books amount (INR)']==120000000:
                t['ALP (INR)']=120000000; t['Adjustment (INR)']=0
                t['Part E evidence / details']='Synthetic reviewer input (illustrative only): cost base INR 100,000,000; actual and assumed comparable OP/OC 20%. Comparable count and Note 13/14 details pending.'
    a=pd.DataFrame(aes,columns=['AE ID','Name','Address','Country','PAN / TIN','Relationship (section 162(1))']); t=pd.DataFrame(tx,columns=['Input ID','Form transaction ID','AE ID','Nature','Note 6 type','Note 7 additional information','Direction','Books amount (INR)','Method','ALP (INR)','Adjustment (INR)','Part E evidence / details'])
    for col in ('Books amount (INR)','ALP (INR)','Adjustment (INR)'): t[col]=pd.to_numeric(t[col],errors='coerce').astype(float)
    return a,t

def make_sections(profile, aes, tx, settings):
    # Every section is shared by Excel and PDF so both use the same data snapshot.
    sections=[]
    def add(part,title,headers,rows,widths=None):
        sections.append(dict(part=part,title=title,headers=headers,rows=rows,widths=widths))
    add('A','Part A: Particulars of the Assessee',['Sl. No.','Particulars','Details'],[[1,'Name',show(val(profile.get('name')))],[2,'Address',show(val(profile.get('address')))],[3,'Permanent Account Number (PAN)',show(val(profile.get('pan')))]],[.09,.39,.52])
    rec=[amount(x) for x in tx.loc[tx['Direction']=='Received','Books amount (INR)']]; paid=[amount(x) for x in tx.loc[tx['Direction']=='Paid','Books amount (INR)']]
    total=lambda a: sum(a) if all(x is not None for x in a) else PENDING
    deemed=0 if settings.get('deemed')=='No' else PENDING; sdt=0 if settings.get('sdt')=='No' else PENDING
    add('B','4. Part B: Aggregate transaction amounts as per books (INR)',['International\nReceived','International\nPaid','Deemed international\nReceived','Deemed international\nPaid','Specified domestic\nReceived','Specified domestic\nPaid'],[[total(rec),total(paid),deemed,deemed,sdt,sdt]])
    add('C','5. List of associated enterprises',['Sl. No.','AE ID','Name','Address','Country / territory','PAN / TIN or other ID','Relationship under section 162(1)'],[[i+1]+[show(val(r[c])) for c in aes.columns] for i,(_,r) in enumerate(aes.iterrows())],[.06,.10,.17,.18,.12,.13,.24])
    add('C','6. Persons involved in deemed international transactions',['Sl. No.','Person ID','Name','Address','Country / territory','PAN / TIN or other ID'],[['','', 'Not applicable (user confirmed)' if settings.get('deemed')=='No' else 'Not covered / confirm applicability','','','']],[.08,.13,.27,.22,.15,.15])
    rows=[]
    for i,(_,r) in enumerate(tx.iterrows()):
        d=val(r['Direction']); n=amount(r['Books amount (INR)']); alp=amount(r['ALP (INR)']); adj=amount(r['Adjustment (INR)'])
        def sides(v): return [show(v) if d=='Received' else (0 if d=='Paid' else PENDING),show(v) if d=='Paid' else (0 if d=='Received' else PENDING)]
        rows.append([i+1,val(r['Form transaction ID']),show(val(r['Note 6 type'])),val(r['AE ID']),show(val(r['Note 7 additional information']))]+sides(n))
        rows.append(['','Aggregate amount as per books','','','']+sides(n))
        rows.append(['','Amount of adjustment','','','']+sides(adj))
        rows.append(['','Arm\'s length price (Part E)','','','']+sides(alp))
    add('C','7. International transactions (amounts in INR)',['Sl. No.','Transaction ID','Transaction type (Note 6)','AE / Person ID','Additional information (Note 7)','Received','Paid'],rows,[.055,.145,.20,.105,.235,.13,.13])
    add('C','8. Advance pricing agreement (APA)',['Ref.','Particulars','Details'],[['i','Is the assessee a signatory to an APA?',settings.get('apa',PENDING)],['a','Date of agreement','Not applicable' if settings.get('apa')=='No' else PENDING],['b','Application acknowledgement number','Not applicable' if settings.get('apa')=='No' else PENDING],['c','Transaction IDs and amounts covered','Not applicable' if settings.get('apa')=='No' else PENDING]],[.09,.53,.38])
    msg='Not applicable (user confirmed)' if settings.get('sdt')=='No' else 'Not covered / confirm applicability'
    add('D','9. Part D: Associated enterprises for specified domestic transactions',['Sl. No.','DAE ID','Name','Address','PAN','Relationship under section 162(2)'],[['','',msg,'','','']],[.08,.12,.29,.18,.12,.21])
    add('D','10. Specified domestic transactions',['Sl. No.','Transaction ID','Transaction type','DAE ID','Received','Paid'],[['','',msg,'','','']],[.08,.16,.35,.13,.14,.14])
    for i,(_,r) in enumerate(tx.iterrows()):
        add('E',f"11. Part E: Arm's length price determination | {val(r['Form transaction ID'])}",['Ref.','Particulars','Details'],[['i','Aggregation with closely linked transactions',PENDING],['i(b)','Transaction ID / total books amount',f"{val(r['Form transaction ID'])} | INR {amount(r['Books amount (INR)']):,.0f}" if amount(r['Books amount (INR)']) is not None else PENDING],['ii','Most appropriate method (section 165)',show(val(r['Method']))],['iii(a)','Comparable count / margin / range or method-specific details',show(val(r['Part E evidence / details']))],['iii(b)','Arm\'s length price (Note 13), INR',show(amount(r['ALP (INR)']))],['iii(c)','Adjustment (INR) / additional Note 14 disclosures',show(amount(r['Adjustment (INR)']))],['iii(d)','Separate benchmarking / other required disclosures',PENDING]],[.10,.50,.40])
    add('F','Part F: Documentation',['Particulars','Details'],[['Conditions for not maintaining fresh documentation (rule 84(4) proviso)',settings.get('fresh',PENDING)],['Information and documents maintained under section 171, where required',settings.get('docs',PENDING)]],[.65,.35])
    add('F','Certification - reserved for the reporting accountant',['Particulars','Details'],[['Statutory opinion and verification','NOT PROVIDED - independent professional examination required'],['Signature / name of accountant',''],['Membership no. / firm name',''],['Firm PAN / firm registration no.',''],['UDIN / place / date','']],[.47,.53])
    return sections


def pdf_form(profile, sections):
    out=BytesIO(); w,h=A4; usable=w-64
    normal=ParagraphStyle('cell',fontName='Times-Roman',fontSize=9,leading=11,spaceAfter=0)
    bold=ParagraphStyle('head',parent=normal,fontName='Times-Bold')
    right=ParagraphStyle('number',parent=normal,alignment=2)
    title=ParagraphStyle('title',parent=bold,fontSize=15,leading=18,alignment=1)
    sub=ParagraphStyle('sub',parent=bold,fontSize=10,leading=13,alignment=1)
    note=ParagraphStyle('note',parent=normal,fontSize=8,leading=10,textColor=colors.HexColor('#733B19'),alignment=1)
    def p(x,style=normal):
        text=(f'{x:,.0f}' if float(x).is_integer() else f'{x:,.2f}') if isinstance(x,(int,float)) else str(x or '')
        return Paragraph(escape(text).replace('\n','<br/>'),style)
    flow=[p(TITLE,title),p(SUBTITLE,sub),p('International and/or specified domestic transactions | Tax year '+val(profile.get('tax_year')),sub),Spacer(1,5),p(NOTICE,note),Spacer(1,10)]
    for s in sections:
        if s['title'].startswith(('7.','9.')): flow.append(PageBreak())
        widths=s['widths'] or [1/len(s['headers'])]*len(s['headers']); n=len(widths)
        data=[[p(s['title'],bold)]+['']*(n-1),[p(x,bold) for x in s['headers']]]
        for row in s['rows']:
            data.append([p(x,right if isinstance(x,(float,int)) and j!=0 else normal) for j,x in enumerate(row)])
        t=Table(data,colWidths=[usable*x for x in widths],repeatRows=2,hAlign='CENTER')
        style=[('SPAN',(0,0),(-1,0)),('BACKGROUND',(0,0),(-1,1),colors.HexColor('#F0F0F0')),('GRID',(0,0),(-1,-1),.45,colors.HexColor('#555555')),('VALIGN',(0,0),(-1,-1),'TOP'),('LEFTPADDING',(0,0),(-1,-1),5),('RIGHTPADDING',(0,0),(-1,-1),5),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]
        if s['title'].startswith('7.'):
            for i in range(3,len(data)):
                if (i-2)%4: style.append(('SPAN',(1,i),(4,i)))
        t.setStyle(TableStyle(style)); flow += [KeepTogether([t,Spacer(1,10)])] if s['part'] in ('E','F') else [t,Spacer(1,10)]
    flow.append(p('Layout reference: '+SOURCE,normal))
    def footer(c,d):
        c.setFont('Helvetica',8); c.setFillColor(colors.HexColor('#666666')); c.drawString(32,22,'TP Copilot | DRAFT - NOT FOR FILING'); c.drawRightString(w-32,22,f'Page {d.page}')
    SimpleDocTemplate(out,pagesize=A4,leftMargin=32,rightMargin=32,topMargin=30,bottomMargin=40).build(flow,onFirstPage=footer,onLaterPages=footer)
    return out.getvalue()


def excel_form(profile,sections):
    out=BytesIO(); wb=xlsxwriter.Workbook(out,{'in_memory':True,'strings_to_formulas':False,'strings_to_urls':False})
    fmt_title=wb.add_format({'bold':True,'font_name':'Times New Roman','font_size':15,'align':'center','valign':'vcenter'})
    fmt_sub=wb.add_format({'bold':True,'font_name':'Times New Roman','text_wrap':True,'align':'center','valign':'vcenter'})
    fmt_note=wb.add_format({'font_color':'#92400E','text_wrap':True,'valign':'vcenter'})
    fmt_section=wb.add_format({'bold':True,'bg_color':'#E6E6E6','border':1,'font_name':'Times New Roman','text_wrap':True,'valign':'vcenter'})
    fmt_head=wb.add_format({'bold':True,'bg_color':'#F1F1F1','border':1,'text_wrap':True,'font_name':'Times New Roman','valign':'vcenter'})
    fmt_text=wb.add_format({'border':1,'text_wrap':True,'font_name':'Times New Roman','valign':'top','font_color':'#166534'})
    fmt_num=wb.add_format({'border':1,'num_format':'#,##0.##;[Red](#,##0.##);0','font_name':'Times New Roman','valign':'top','font_color':'#166534'})
    fmt_calc=wb.add_format({'border':1,'num_format':'#,##0.##;[Red](#,##0.##);0','font_name':'Times New Roman','valign':'top','font_color':'#000000'})
    fmt_pending=wb.add_format({'border':1,'text_wrap':True,'font_name':'Times New Roman','valign':'top','font_color':'#92400E','bg_color':'#FFF7ED'})
    sheets={}; pos={}; c_amount_rows=[]; b_cells=[]; e_links=[]; c_links=[]; directions=[]
    for s in sections:
        part=s['part']; n=len(s['headers'])
        if part not in sheets:
            ws=wb.add_worksheet('Part '+part); sheets[part]=ws; pos[part]=5
            ws.hide_gridlines(2); ws.set_paper(9); ws.set_landscape(); ws.fit_to_pages(1,0); ws.set_margins(.3,.3,.4,.4); ws.freeze_panes(5,0)
            cols={'A':[10,42,60],'B':[23]*6,'C':[9,23,32,24,40,20,20],'D':[10,20,37,25,22,29],'E':[13,66,64],'F':[64,65]}[part]
            for c,width in enumerate(cols): ws.set_column(c,c,width)
            last=len(cols)-1
            ws.merge_range(0,0,0,last,TITLE,fmt_title); ws.set_row(0,25)
            ws.merge_range(1,0,1,last,SUBTITLE,fmt_sub); ws.set_row(1,30)
            ws.merge_range(2,0,2,last,'Tax year: '+val(profile.get('tax_year'))+' | '+val(profile.get('name')),fmt_sub)
            ws.merge_range(3,0,3,last,NOTICE,fmt_note); ws.set_row(3,32)
            ws.set_footer('&LTP Copilot - DRAFT&RPage &P of &N')
        ws=sheets[part]; start=pos[part]; ws.merge_range(start,0,start,n-1,s['title'],fmt_section); ws.set_row(start,30)
        for j,x in enumerate(s['headers']): ws.write(start+1,j,x,fmt_head)
        ws.set_row(start+1,42)
        for i,row in enumerate(s['rows']):
            r=start+2+i; ws.set_row(r,max(30, min(150, 15*max(2,max((len(str(x))//(18 if part=='C' else 48)+1 for x in row),default=1)))) )
            is_tx=s['title'].startswith('7.'); merged=is_tx and i%4!=0
            for j,x in enumerate(row):
                if merged and j==1: ws.merge_range(r,1,r,4,x,fmt_text); continue
                if merged and 2<=j<=4: continue
                fmt=fmt_num if isinstance(x,(int,float)) else fmt_pending if x==PENDING or 'pending' in str(x).lower() else fmt_text
                ws.write(r,j,x,fmt)
            if is_tx and i%4==0:
                c_amount_rows.append(r+1)
                # Direction is passed separately below; zero-value paid/received entries remain literal where ambiguous.
                directions.append(5 if row[5]!=0 else 6 if row[6]!=0 else None)
            if is_tx and i%4==1:
                for j,col in [(5,'F'),(6,'G')]:
                    if isinstance(row[j],(int,float)): ws.write_formula(r,j,f'={col}{r}',fmt_calc,row[j])
            if is_tx and i%4 in (2,3): c_links.append((r,row,i//4,i%4))
            if part=='B': b_cells.append((r,row))
            if part=='E' and i in (4,5): e_links.append((r,row,i))
        pos[part]=start+len(s['rows'])+4
    # Cached cross-sheet formulas: Part B uses actual Part C book rows, not reconciliation differences.
    if b_cells:
        r,row=b_cells[0]; ws=sheets['B']
        for j,col in [(0,'F'),(1,'G')]:
            if isinstance(row[j],(int,float)):
                refs=','.join(f"'Part C'!{col}{k}" for k in c_amount_rows)
                ws.write_formula(r,j,'=SUM('+refs+')' if refs else '=0',fmt_calc,row[j])
    for r,row,idx,kind in c_links:
        er,_,_=e_links[idx*2+(0 if kind==3 else 1)]
        for j in (5,6):
            if isinstance(row[j],(int,float)) and j==directions[idx] and isinstance(e_links[idx*2+(0 if kind==3 else 1)][1][2],(int,float)):
                sheets['C'].write_formula(r,j,f"='Part E'!C{er+1}",fmt_calc,row[j])
    for part,ws in sheets.items():
        ws.merge_range(pos[part],0,pos[part],{'A':2,'B':5,'C':6,'D':5,'E':2,'F':1}[part],'Reference: '+SOURCE,fmt_note); ws.set_row(pos[part],27)
    wb.close(); return out.getvalue()
