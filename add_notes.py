"""Add README, Findings and Validation sheets to the built workbook."""
import csv, openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
wb=openpyxl.load_workbook('retail_sales_analysis.xlsx')
def add(name,pos,rows,widths):
    ws=wb.create_sheet(name,pos)
    for r in rows: ws.append(r)
    for k,w in zip('ABCDEFG',widths): ws.column_dimensions[k].width=w
    for row in ws.iter_rows():
        for c in row: c.font=Font(name='Arial'); c.alignment=Alignment(wrap_text=True,vertical='top')
    for c in ws[1]: c.font=Font(name='Arial',bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F3864')
readme=[l for l in open('README.md',encoding='utf-8').read().splitlines() if l.strip()]
add('README',0,[['Retail profitability (simulated, synthetic data) - Task 02']]+[[l.lstrip('# ')] for l in readme[1:]],[110])
F=[['#','Finding (figures as of the supplied file; typed text, does not auto-update)'],
[1,'Overall: net sales 699,180, gross profit 244,662.88, gross margin 35.0%, return rate 8.1% (39 of 483 valid transactions).'],
[2,'March had the highest net sales (150,400) but the lowest margin (33.1%). February had the highest margin (37.1%).'],
[3,'Home led on net sales (190,450), gross profit (68,606.18) and margin (36.0%). Office had the lowest margin (33.9%).'],
[4,'West had the highest net sales (195,320); North had the highest margin (36.2%). South was lowest on net sales (142,400) and margin (33.6%) and highest on return rate (9.7%).'],
[5,'Monthly return rate ranged from 4.0% (May) to 11.7% (February). Monthly groups are small, so a few returns move the rate a lot.']]
add('Findings',1,F,[5,110])
add('Validation',len(wb.sheetnames),list(csv.reader(open('validation_results.csv'))),[9,40,28,40,40,9,28])
wb.save('retail_sales_analysis.xlsx')
