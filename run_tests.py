"""Run validation cases and save observed results (test_log.txt, validation_results.csv)."""
import csv, subprocess, openpyxl
H='order_id,date,region,category,quantity,unit_price,unit_cost,returned\n'
def build(src,out): return subprocess.run(['python','build_workbook.py',src,out],capture_output=True,text=True)
def recalc(p):
    subprocess.run(['soffice','--headless','--convert-to','xlsx','--outdir','recalculated',p],capture_output=True,check=True)
    return openpyxl.load_workbook('recalculated/'+p,data_only=True)
res=[]
def rec(i,case,inp,exp,obs,ev):
    res.append([i,case,inp,exp,obs,'PASS' if exp==obs else 'FAIL',ev])

# 1 normal
build('retail-sales-raw.csv','t1.xlsx'); wb=recalc('t1.xlsx')
r=[x for x in wb['Month_Category'].iter_rows(values_only=True) if x[0]=='2026-01' and x[1]=='Office'][0]
import pandas as pd
d=pd.read_csv('retail-sales-raw.csv').drop_duplicates()
d=d[(d.date.str.startswith('2026-01'))&(d.category.str.strip().str.title()=='Office')&d.unit_price.notna()&(d.returned==0)]
ns=(d.quantity*d.unit_price).sum(); gp=ns-(d.quantity*d.unit_cost).sum()
rec('V1','Normal: Jan 2026 Office, workbook vs independent pandas','retail-sales-raw.csv',
    f'net_sales={ns:.2f}; gross_profit={gp:.2f}',f'net_sales={r[2]:.2f}; gross_profit={r[3]:.2f}','Month_Category sheet; run_tests.py')
# 2 empty input
open('synthetic_empty.csv','w').write(H)
p=build('synthetic_empty.csv','t2.xlsx')
rec('V2','Empty input (header only)','synthetic_empty.csv','ERROR: input has no data rows; no workbook created',p.stderr.strip(),'test_log.txt')
# 3 constraint violations
open('synthetic_bad.csv','w').write(H+
 'SYN-1,2026-01-01,North,Office,2,100,60,0\nSYN-2,invalid-date,North,Office,2,100,60,0\n'
 'SYN-3,2026-01-02,North,Office,-1,100,60,0\nSYN-4,2026-01-02,North,Office,1,,60,0\n'
 'SYN-5,2026-01-02,North,Office,1,100,60,2\nSYN-1,2026-01-01,North,Office,2,100,60,0\n')
build('synthetic_bad.csv','t3.xlsx'); wb=recalc('t3.xlsx')
got=[x[9].replace('Excluded: ','') for x in list(wb['Clean_Data'].iter_rows(values_only=True))[1:]]
rec('V3','Constraint violations are excluded','synthetic_bad.csv',
    'Valid | invalid date | not positive | missing price | bad return flag | duplicate',' | '.join(got),'Clean_Data status column')
# 4 zero denominator
open('synthetic_allreturned.csv','w').write(H+'SYN-9,2026-01-01,North,Office,2,100,60,1\n')
build('synthetic_allreturned.csv','t4.xlsx'); wb=recalc('t4.xlsx')
x=list(wb['Month_Category'].iter_rows(values_only=True))[1]
rec('V4','Zero net sales gives N/A margin','synthetic_allreturned.csv','net_sales=0; margin=N/A',f'net_sales={x[2]:.0f}; margin={x[4]}','Month_Category sheet')
# 5 reconciliation
wb=openpyxl.load_workbook('recalculated/t1.xlsx',data_only=True)
chk=[x[1] for x in wb['Summary'].iter_rows(values_only=True) if str(x[0]).startswith('Check')]
rec('V5','Row and total reconciliation','retail-sales-raw.csv','PASS, PASS, PASS',', '.join(chk),'Summary sheet checks')

with open('validation_results.csv','w',newline='') as f:
    w=csv.writer(f); w.writerow(['case_id','case','input','expected','observed','status','evidence']); w.writerows(res)
with open('test_log.txt','w') as f:
    for r in res: f.write(f'[{r[5]}] {r[0]} {r[1]}\n  input:    {r[2]}\n  expected: {r[3]}\n  observed: {r[4]}\n\n')
print(open('test_log.txt').read())
