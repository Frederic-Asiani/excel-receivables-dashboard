"""Independent verification of the workbook and optional recalculated filter variants.
Usage: python verify_dashboard.py
Optionally create copies with B6/H6 changed, recalculate with a spreadsheet engine,
then place their XLSX files in qa-output/recalc before running this verification.
"""
from pathlib import Path
from datetime import date
from decimal import Decimal
from collections import defaultdict
import csv,json,zipfile
from openpyxl import load_workbook
BASE=Path(__file__).resolve().parent
CUTOFF=date(2026,12,31)
rows=list(csv.DictReader((BASE/'factures.csv').open(encoding='utf-8')))
assert len(rows)==240 and len({r['Facture_ID'] for r in rows})==240
assert len({r['Client_ID'] for r in rows})==30
assert len({(r['Segment'],r['Zone']) for r in rows})==12
assert all(date.fromisoformat(r['Date_facture'])<=CUTOFF for r in rows)
D=lambda x:Decimal(str(x))
def close(a,b,atol=Decimal('0.000001')):
    assert abs(D(a)-D(b))<=atol, (a,b)
def calculate(segment,zone):
    group=[r for r in rows if (segment=='Tous' or r['Segment']==segment) and (zone=='Toutes' or r['Zone']==zone)]
    agg=defaultdict(lambda:[Decimal('0'),Decimal('0'),0])
    age={b:Decimal('0') for b in ['Non échu','1–30 j','31–60 j','61–90 j','91+ j']};cnt=defaultdict(int)
    bill=paid=late=Decimal('0')
    vint={i:[Decimal('0'),Decimal('0')] for i in range(1,13)}
    for r in group:
        x,y=D(r['Facturé_USD']),D(r['Payé_USD']);assert 0<=y<=x
        balance=x-y;agg[r['Client_ID']][0]+=balance
        bill+=x;paid+=y
        m=date.fromisoformat(r['Date_facture']).month;vint[m][0]+=x;vint[m][1]+=y
        if balance==0:continue
        days=max(0,(CUTOFF-date.fromisoformat(r['Échéance'])).days)
        bucket='Non échu' if days==0 else '1–30 j' if days<=30 else '31–60 j' if days<=60 else '61–90 j' if days<=90 else '91+ j'
        age[bucket]+=balance;cnt[bucket]+=1
        if date.fromisoformat(r['Échéance'])<CUTOFF:
            late+=balance;agg[r['Client_ID']][1]+=balance;agg[r['Client_ID']][2]=max(agg[r['Client_ID']][2],days)
    balance=bill-paid
    assert sum(age.values())==balance
    return len(group),[bill,paid,balance,late,late/balance if balance else 0,age['91+ j'],paid/bill if bill else 0],age,cnt,vint,sorted([(k,*v) for k,v in agg.items() if v[1]>0],key=lambda v:(-v[2],v[0]))[:5]

def verify_workbook(path,segment,zone):
    source=load_workbook(path,data_only=True)
    s=source['Dashboard'];c=source['Calculs'];n,expected,age,cnt,vint,top=calculate(segment,zone)
    assert s['B6'].value==segment and s['H6'].value==zone
    assert s['R6'].value==str(n)+' factures'
    for i,v in enumerate(expected,5):close(c[f'B{i}'].value,v)
    close(c['B12'].value,0);close(c['B21'].value,0)
    for cell,v in zip(['B9','F9','J9','N9','R9','L33','Q33'],expected):close(s[cell].value,v)
    for i,(k,v) in enumerate(age.items(),16):
        assert c[f'A{i}'].value==k
        close(c[f'B{i}'].value,v);close(c[f'C{i}'].value,cnt[k])
    for i,(month,values) in enumerate(vint.items(),25):
        close(c[f'B{i}'].value,values[0]);close(c[f'C{i}'].value,values[1])
    for i,(k,bal,late,days) in enumerate(top,33):
        assert s[f'D{i}'].value==k,(k,s[f'D{i}'].value)
        close(s[f'F{i}'].value,late);close(s[f'H{i}'].value,bal);close(s[f'J{i}'].value,days)
    for sh in source.worksheets:
        assert not [cell.coordinate for row in sh for cell in row if cell.data_type=='e'],sh.title
    return {'file':path.name,'segment':segment,'zone':zone,'invoices':n,'balance_usd':float(expected[2]),'overdue_usd':float(expected[3]),'overdue_ratio':float(expected[4]),'status':'pass'}

def main():
    default=BASE/'Pilotage-Creances-Clients.xlsx'
    expected_file=json.loads((BASE/'results.json').read_text())
    for r in expected_file['all_filter_combinations']:
        n,expected,age,cnt,vint,top=calculate(r['segment'],r['zone'])
        assert n==r['invoices']
        for v,k in zip(expected,['billed_usd','paid_usd','balance_usd','overdue_usd','overdue_ratio','overdue_91plus_usd','collection_ratio']):close(v,r[k])
    tested=[verify_workbook(default,'Tous','Toutes')]
    raw=load_workbook(default,data_only=True)['Factures']
    # Check invoice exactly at cutoff is not overdue.
    for r in rows:
        if date.fromisoformat(r['Échéance'])==CUTOFF:
            i=4+int(r['Facture_ID'].split('-')[1]);assert raw[f'K{i}'].value=='Non échue' or raw[f'K{i}'].value=='Soldée'
            assert raw[f'J{i}'].value==0
    formulas=load_workbook(default,data_only=False)
    assert len(formulas['Dashboard']._charts)==2
    assert len(formulas['Dashboard'].data_validations.dataValidation)==2
    assert 'TableFactures' in formulas['Factures'].tables
    for cell in ['I5','J5','K5','L5','M5']:assert formulas['Factures'][cell].data_type=='f'
    assert formulas['Calculs']['I5'].data_type=='f'
    assert 'IFERROR' in formulas['Calculs']['B9'].value
    for fn,segment,zone in [('PME-Est.xlsx','PME','Est'),('Institutions-Sud.xlsx','Institutions','Sud')]:
        path=BASE/'qa-output'/'recalc'/fn
        if path.exists():tested.append(verify_workbook(path,segment,zone))
    report={'status':'pass','csv_rows':240,'unique_clients':30,'segment_zone_combinations':12,'independent_filter_combinations_checked':20,'currency':'USD','cutoff':str(CUTOFF),'default_xlsx_formula_caches':'pass','charts_native':2,'data_validation_selectors':2,'source_excel_table':True,'recalculation_tests':tested,'equal_due_date_test':'pass','data_note':'100% synthetic; no source personal data','rendering_note':'dashboard-preview.png is first page of an actual LibreOffice Calc PDF export, not a mock-up; Microsoft Excel was not available in the test environment.'}
    (BASE/'validation.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n')
    print(json.dumps(report,ensure_ascii=False,indent=2))
if __name__=='__main__':main()
