"""Build the Task 02 workbook.  Usage: python build_workbook.py input.csv output.xlsx"""
import sys, csv, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference

COLS=['order_id','date','region','category','quantity','unit_price','unit_cost','returned']
src,out=sys.argv[1],sys.argv[2]
with open(src,newline='') as f:
    rd=csv.DictReader(f); rows=list(rd)
    missing=[c for c in COLS if c not in (rd.fieldnames or [])]
if missing: sys.exit(f"ERROR: missing column(s): {missing}")
if not rows: sys.exit("ERROR: input has no data rows; no workbook created")

def num(x):
    try: return float(x)
    except ValueError: return x
def isdate(s):
    try: dt.date.fromisoformat(s); return True
    except ValueError: return False

wb=Workbook(); wb.remove(wb.active)
HF=PatternFill('solid',fgColor='1F3864')
def sheet(name,header,widths):
    ws=wb.create_sheet(name); ws.append(header)
    for i,w in enumerate(widths): ws.column_dimensions['ABCDEFGHIJKLMNOPQ'[i]].width=w
    return ws

raw=sheet('Raw_Data',COLS,[12,13,9,14,10,11,11,10])
for r in rows:
    raw.append([r['order_id'],r['date'],r['region'],r['category'],num(r['quantity']),num(r['unit_price']),num(r['unit_cost']),num(r['returned'])])
n=len(rows)+1

c=sheet('Clean_Data',['order_id','date','month','region','category','quantity','unit_price','unit_cost','returned','status','valid','net_sales','cost','gross_profit'],
        [12,13,10,9,14,10,11,11,10,24,7,12,12,13])
for i,r in enumerate(rows,2):
    R=lambda col:f"Raw_Data!{col}{i}"
    # date validity is checked in Python (text-to-date in Excel depends on locale)
    datecheck=f'IF({R("B")}="{r["date"]}",{"TRUE" if isdate(r["date"]) else "FALSE"},FALSE)'
    status=(f'=IF(COUNTIF(Raw_Data!$A$2:A{i},{R("A")})>1,"Excluded: duplicate",'
            f'IF(NOT({datecheck}),"Excluded: invalid date",'
            f'IF(NOT(ISNUMBER({R("F")})),"Excluded: missing price",'
            f'IF(NOT(ISNUMBER({R("E")})),"Excluded: bad quantity",'
            f'IF(OR({R("E")}<=0,{R("F")}<=0),"Excluded: not positive",'
            f'IF(NOT(ISNUMBER({R("G")})),"Excluded: missing cost",'
            f'IF(AND({R("H")}<>0,{R("H")}<>1),"Excluded: bad return flag","Valid")))))))')
    c.append([f'={R("A")}',f'={R("B")}',f'=IF(K{i}=1,LEFT(B{i},7),"")',f'=TRIM({R("C")})',f'=PROPER(TRIM({R("D")}))',
      f'={R("E")}',f'=IF(ISBLANK({R("F")}),"",{R("F")})',f'={R("G")}',f'={R("H")}',status,f'=IF(J{i}="Valid",1,0)',
      f'=IF(AND(K{i}=1,I{i}=0),F{i}*G{i},0)',f'=IF(AND(K{i}=1,I{i}=0),F{i}*H{i},0)',f'=L{i}-M{i}'])
    for col in 'HLMN': c[f'{col}{i}'].number_format='#,##0.00'

def rng(col): return f'Clean_Data!${col}$2:${col}${n}'
good=[r for r in rows if isdate(r['date'])]
months=sorted({r['date'][:7] for r in good})
regions=sorted({r['region'].strip() for r in rows}); cats=sorted({r['category'].strip().title() for r in rows})

def measures(ws,i,first,crit):
    """net_sales, gross_profit, margin_pct, return_rate starting at column index first"""
    L='ABCDEFGHIJ'; a,b,m,rr=[L[first+k] for k in range(4)]
    s=''.join(f',{rng(col)},{ref}' for col,ref in crit)
    ws[f'{a}{i}']=f'=SUMIFS({rng("L")}{s})' if crit else f'=SUM({rng("L")})'
    ws[f'{b}{i}']=f'=SUMIFS({rng("N")}{s})' if crit else f'=SUM({rng("N")})'
    ws[f'{m}{i}']=f'=IF({a}{i}=0,"N/A",{b}{i}/{a}{i})'
    ws[f'{rr}{i}']=f'=IFERROR(COUNTIFS({rng("K")},1,{rng("I")},1{s})/COUNTIFS({rng("K")},1{s}),"N/A")'
    ws[f'{a}{i}'].number_format=ws[f'{b}{i}'].number_format='#,##0.00'
    ws[f'{m}{i}'].number_format=ws[f'{rr}{i}'].number_format='0.0%'

M=['net_sales','gross_profit','margin_pct','return_rate']
a=sheet('Analysis',['month','region','category']+M,[10,10,14,14,14,12,12])
i=2
for mo in months:
    for rg in regions:
        for ct in cats:
            a[f'A{i}'],a[f'B{i}'],a[f'C{i}']=mo,rg,ct
            measures(a,i,3,[('C',f'A{i}'),('D',f'B{i}'),('E',f'C{i}')]); i+=1

mc=sheet('Month_Category',['month','category']+M,[10,14,14,14,12,12])
i=2
for mo in months:
    for ct in cats:
        mc[f'A{i}'],mc[f'B{i}']=mo,ct; measures(mc,i,2,[('C',f'A{i}'),('E',f'B{i}')]); i+=1

s=sheet('Summary',['group']+M,[34,14,14,12,12])
i=2; blocks={}
for title,col,vals in [('By month','C',months),('By category','E',cats),('By region','D',regions)]:
    s[f'A{i}']=title; s[f'A{i}'].font=Font(name='Arial',bold=True); i+=1; start=i
    for v in vals:
        s[f'A{i}']=v; measures(s,i,1,[(col,f'A{i}')]); i+=1
    blocks[title]=(start,i-1); i+=1
s[f'A{i}']='TOTAL'; measures(s,i,1,[]); total=i; i+=2
s[f'A{i}']='Row reconciliation'; s[f'A{i}'].font=Font(name='Arial',bold=True); i+=1
first=i
for lab in ['duplicate','invalid date','missing price','bad quantity','not positive','missing cost','bad return flag']:
    s[f'A{i}']=f'Excluded: {lab}'; s[f'B{i}']=f'=COUNTIF({rng("J")},A{i})'; i+=1
s[f'A{i}']='Valid rows'; s[f'B{i}']=f'=COUNTIF({rng("J")},"Valid")'; i+=1
s[f'A{i}']='Raw rows'; s[f'B{i}']=f'=COUNTA(Raw_Data!A2:A{n})'; i+=1
s[f'A{i}']='Check: excluded + valid = raw'; s[f'B{i}']=f'=IF(SUM(B{first}:B{i-2})=B{i-1},"PASS","FAIL")'; i+=1
for name,ws_,col in [('Check: month x category = total','Month_Category','C'),('Check: detail sheet = total','Analysis','D')]:
    s[f'A{i}']=name; s[f'B{i}']=f'=IF(ABS(SUM({ws_}!{col}:{col})-B{total})<0.01,"PASS","FAIL")'; i+=1

ch=BarChart(); ch.title='Net sales and gross profit by month'; ch.roundedCorners=False
lo,hi=blocks['By month']
ch.add_data(Reference(s,min_col=2,max_col=3,min_row=1,max_row=1),titles_from_data=True) if False else None
from openpyxl.chart import Series
for col,t in [(2,'Net sales'),(3,'Gross profit')]:
    ch.series.append(Series(Reference(s,min_col=col,min_row=lo,max_row=hi),title=t))
ch.set_categories(Reference(s,min_col=1,min_row=lo,max_row=hi))
ch.x_axis.delete=False; ch.y_axis.delete=False; ch.legend.overlay=False; ch.title.overlay=False
ch.width=18; s.add_chart(ch,'G2')

for ws in wb:
    ws.freeze_panes='A2'
    for row in ws.iter_rows():
        for x in row: x.font=Font(name='Arial',bold=x.font.bold)
    for x in ws[1]: x.font=Font(name='Arial',bold=True,color='FFFFFF'); x.fill=HF
    if ws.title!='Summary': ws.auto_filter.ref=ws.dimensions
wb.save(out)
