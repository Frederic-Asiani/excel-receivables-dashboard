"""Generate a reproducible fictional receivables portfolio and native Excel dashboard.
Run: python build_dashboard.py
Python 3.10+ and XlsxWriter. Monetary source data is stored in integer cents internally.
No personal or actual business data are used.
"""
from pathlib import Path
from datetime import date, timedelta, datetime
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
import csv, json, random
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

OUT=Path(__file__).resolve().parent
CUTOFF=date(2026,12,31)
SEGMENTS=['PME','Grandes entreprises','Institutions']
ZONES=['Centre','Est','Ouest','Sud']
BUCKETS=['Non échu','1–30 j','31–60 j','61–90 j','91+ j']
SEED=20261225
r=random.Random(SEED)

def generate():
    clients=[dict(Client_ID=f'CL-{i+1:03}',Segment=SEGMENTS[i%3],Zone=ZONES[(i//3)%4]) for i in range(30)]
    rows=[]
    for i in range(240):
        client=clients[i%30]
        issued=date(2026,1,1)+timedelta(days=r.randrange(360))
        terms=r.choice([30,45,60])
        due=issued+timedelta(days=terms)
        amount=r.randrange(250,9001,25)*100+r.choice([0,25,50,75])
        age=(CUTOFF-due).days
        # Analytical scenarios only: payment amounts are aggregate payments received by the cutoff.
        # Payment probabilities depend on simulated days since invoice issuance, not real behaviour.
        if age>90:
            pct=r.choices([0,25,50,75,100],weights=[9,15,15,17,44])[0]
        elif age>0:
            pct=r.choices([0,25,50,75,100],weights=[11,15,14,17,43])[0]
        else:
            pct=r.choices([0,25,50,75,100],weights=[30,18,15,9,28])[0]
        paid=(amount*pct+50)//100
        balance=amount-paid
        days=max(0,age) if balance else 0
        status='Soldée' if not balance else ('En retard' if age>0 else 'Non échue')
        bucket='Soldée' if not balance else ('Non échu' if days==0 else '1–30 j' if days<=30 else '31–60 j' if days<=60 else '61–90 j' if days<=90 else '91+ j')
        rows.append({**client,'Facture_ID':f'F-{i+1:04}','Date_facture':issued.isoformat(),'Échéance':due.isoformat(),'Facturé_cent':amount,'Payé_cent':paid,'Solde_cent':balance,'Retard_j':days,'Statut':status,'Tranche':bucket})
    return rows

def money(n):return n/100
def summarize(rows, segment='Tous', zone='Toutes'):
    sel=[x for x in rows if (segment=='Tous' or x['Segment']==segment) and (zone=='Toutes' or x['Zone']==zone)]
    billed=sum(x['Facturé_cent'] for x in sel);paid=sum(x['Payé_cent'] for x in sel);balance=billed-paid
    overdue=sum(x['Solde_cent'] for x in sel if x['Statut']=='En retard')
    age91=sum(x['Solde_cent'] for x in sel if x['Tranche']=='91+ j')
    aging=[{'bucket':b,'balance_usd':money(sum(x['Solde_cent'] for x in sel if x['Tranche']==b)), 'invoices':sum(x['Tranche']==b for x in sel)} for b in BUCKETS]
    groups=defaultdict(lambda:[0,0,0])
    for x in sel:
        groups[x['Client_ID']][0]+=x['Solde_cent']
        if x['Statut']=='En retard':
            groups[x['Client_ID']][1]+=x['Solde_cent']
            groups[x['Client_ID']][2]=max(groups[x['Client_ID']][2],x['Retard_j'])
    top=[{'client':k,'overdue_usd':money(v[1]),'balance_usd':money(v[0]),'max_days_overdue':v[2]} for k,v in sorted(groups.items(),key=lambda x:(-x[1][1],x[0])) if v[1]>0][:5]
    trend=[{'month':f'{m:02d}/2026','billed_usd':money(sum(x['Facturé_cent'] for x in sel if int(x['Date_facture'][5:7])==m)), 'paid_usd':money(sum(x['Payé_cent'] for x in sel if int(x['Date_facture'][5:7])==m))} for m in range(1,13)]
    return {'segment':segment,'zone':zone,'invoices':len(sel),'clients':len({x['Client_ID'] for x in sel}),'billed_usd':money(billed),'paid_usd':money(paid),'balance_usd':money(balance),'overdue_usd':money(overdue),'overdue_ratio':overdue/balance if balance else 0,'overdue_91plus_usd':money(age91),'collection_ratio':paid/billed if billed else 0,'aging':aging,'top5':top,'invoice_vintage':trend}

def generate_workbook(rows, metrics):
    file=OUT/'Pilotage-Creances-Clients.xlsx'
    w=xlsxwriter.Workbook(file,{'strings_to_urls':False})
    w.set_properties({'title':'Pilotage du poste clients | Data Analytics Studio','subject':'Analyse descriptive de créances clients synthétiques','author':'Freddy Asiani','company':'Data Analytics Studio','comments':'Données 100 % synthétiques. Aucun client ni facture réelle.'})
    w.set_calc_mode('auto')
    dash=w.add_worksheet('Dashboard')
    raw=w.add_worksheet('Factures')
    calc=w.add_worksheet('Calculs')
    guide=w.add_worksheet('Guide')
    # Colors — graphite, cyan, slate, white
    ink='#132632'; navy='#0C2030'; cyan='#00A9CB'; teal='#007A99'; blue='#1485AA'; muted='#59717E'; soft='#E9F3F6'; line='#D5E6EC'; pale='#F3F8FA'; white='#FFFFFF'; amber='#C47926'; red='#C45647'
    def fm(**kw):return w.add_format(kw)
    bg=fm(bg_color=pale)
    title=fm(font_name='Aptos Display',font_size=26,bold=True,font_color=white,bg_color=navy,valign='vcenter')
    sub=fm(font_name='Aptos',font_size=12,font_color='#C2E7EE',bg_color=navy,valign='vcenter')
    badge=fm(font_name='Aptos',font_size=10,bold=True,font_color=navy,bg_color='#70E1F2',align='center',valign='vcenter')
    caps=fm(font_name='Aptos',font_size=11,bold=True,font_color=teal,valign='vcenter')
    meta=fm(font_name='Aptos',font_size=10,font_color=muted,valign='vcenter')
    filter_fmt=fm(font_name='Aptos',font_size=12,bold=True,font_color=ink,bg_color=white,bottom=2,bottom_color=cyan,valign='vcenter',align='left')
    date_fmt=fm(num_format='dd/mm/yyyy',font_name='Aptos',font_color=ink,bold=True,bg_color=white,bottom=2,bottom_color=cyan,valign='vcenter',align='center')
    cardlabel=fm(font_name='Aptos',font_size=11,bold=True,font_color=muted,bg_color=white,valign='vcenter',indent=1,top=2,top_color=cyan)
    cardvalue=fm(font_name='Aptos Display',font_size=24,bold=True,font_color=ink,bg_color=white,valign='vcenter',align='left',indent=1,num_format='#,##0 "USD"')
    cardpct=fm(font_name='Aptos Display',font_size=25,bold=True,font_color=teal,bg_color=white,valign='vcenter',align='left',indent=1,num_format='0.0%')
    cardnote=fm(font_name='Aptos',font_size=9,font_color=muted,bg_color=white,valign='vcenter',indent=1,bottom=1,bottom_color=line,text_wrap=True)
    section=fm(font_name='Aptos',font_size=13,bold=True,font_color=white,bg_color=navy,valign='vcenter')
    tablehead=fm(font_name='Aptos',font_size=10,bold=True,font_color=teal,bg_color=soft,valign='vcenter',bottom=1,bottom_color=line)
    cell=fm(font_name='Aptos',font_size=11,font_color=ink,bg_color=white,bottom=1,bottom_color=line,valign='vcenter')
    usd=fm(font_name='Aptos',font_size=11,font_color=ink,bg_color=white,bottom=1,bottom_color=line,valign='vcenter',num_format='#,##0.00')
    no=fm(font_name='Aptos',font_size=10,font_color=muted,bg_color=white,bottom=1,bottom_color=line,valign='vcenter',num_format='0')
    foot=fm(font_name='Aptos',font_size=10,font_color=muted,text_wrap=True,valign='vcenter')
    raw_date=fm(num_format='dd/mm/yyyy')
    raw_usd=fm(num_format='#,##0.00')
    raw_int=fm(num_format='0')
    raw_head=fm(bold=True,font_color=white,bg_color=navy,valign='vcenter')
    money_num=fm(num_format='#,##0.00')
    ratio_num=fm(num_format='0.0%')
    base=5;end=base+len(rows)-1
    # Dashboard canvas; print as one sheet and freeze underlying tables.
    dash.hide_gridlines(2);dash.set_zoom(85)
    dash.set_column('A:A',2.5);dash.set_column('B:U',10.5);dash.set_column('V:V',2.5)
    for rr in range(50):dash.set_row(rr,19,bg)
    dash.set_row(0,35);dash.set_row(1,26);dash.set_row(3,19);dash.set_row(5,27)
    dash.merge_range('B1:Q1','PILOTAGE DU POSTE CLIENTS',title)
    dash.merge_range('R1:U1','FINANCE | EXCEL',badge)
    dash.merge_range('B2:U2','Freddy Asiani  •  Data Analytics Studio  /  Cas de recouvrement simulé',sub)
    dash.merge_range('B4:F4','SEGMENT CLIENT',caps)
    dash.merge_range('H4:L4','ZONE',caps)
    dash.merge_range('N4:Q4','DATE D’ARRÊTÉ (FIXE)',caps)
    dash.merge_range('R4:U4','PÉRIMÈTRE',caps)
    dash.merge_range('B6:F6','Tous',filter_fmt)
    dash.merge_range('H6:L6','Toutes',filter_fmt)
    dash.merge_range('N6:Q6','',date_fmt);dash.write_datetime('N6',datetime.combine(CUTOFF,datetime.min.time()),date_fmt)
    dash.merge_range('R6:U6','',filter_fmt)
    dash.write_formula('R6',f'=SUM(Factures!M{base}:M{end})&" factures"',fm(font_name='Aptos',font_size=12,bold=True,font_color=ink,bg_color=white,bottom=2,bottom_color=cyan,valign='vcenter',align='center'),f'{metrics["invoices"]} factures')
    dash.data_validation('B6',{'validate':'list','source':['Tous',*SEGMENTS],'input_title':'Segment','input_message':'Choisir un segment ou Tous','error_title':'Valeur non valide','error_message':'Choisir dans la liste.'})
    dash.data_validation('H6',{'validate':'list','source':['Toutes',*ZONES],'input_title':'Zone','input_message':'Choisir une zone ou Toutes','error_title':'Valeur non valide','error_message':'Choisir dans la liste.'})
    cards=[('B8:E8','B9:E10','B11:E11','FACTURÉ','Calculs!B5','billed_usd','Montant total à date',False),
           ('F8:I8','F9:I10','F11:I11','ENCAISSÉ','Calculs!B6','paid_usd','Paiements à date',False),
           ('J8:M8','J9:M10','J11:M11','SOLDE CLIENTS','Calculs!B7','balance_usd','Facturé − encaissé',False),
           ('N8:Q8','N9:Q10','N11:Q11','EN RETARD','Calculs!B8','overdue_usd','Échéance < arrêté',False),
           ('R8:U8','R9:U10','R11:U11','TAUX EN RETARD','Calculs!B9','overdue_ratio','En retard / solde ouvert',True)]
    for a,b,c,label,ref,key,note,is_pct in cards:
        dash.merge_range(a,label,cardlabel);dash.merge_range(b,'',cardpct if is_pct else cardvalue)
        dash.write_formula(b.split(':')[0],'='+ref,cardpct if is_pct else cardvalue,metrics[key])
        dash.merge_range(c,note,cardnote)
    # Native source table.
    raw.hide_gridlines(2);raw.freeze_panes(4,2)
    raw.merge_range('A1:M1','01  |  BASE DES FACTURES SIMULÉES',title)
    raw.merge_range('A2:M2','Date d’arrêté fixe : 31/12/2026 • Montants USD • Clients anonymes fictifs',sub)
    heads=['Facture_ID','Client_ID','Segment','Zone','Date_facture','Échéance','Facturé_USD','Payé_USD','Solde_USD','Retard_j','Statut','Tranche','Inclus']
    raw.set_row(0,36);raw.set_row(1,23)
    raw.set_column('A:B',16);raw.set_column('C:C',25);raw.set_column('D:D',15);raw.set_column('E:F',16);raw.set_column('G:I',16);raw.set_column('J:J',13);raw.set_column('K:L',17);raw.set_column('M:M',12)
    raw.add_table(3,0,3+len(rows),12,{'name':'TableFactures','style':'Table Style Medium 2','columns':[{'header':h} for h in heads]})
    # As-of date is a named constant in the source dashboard. Display date is not a filter.
    # All computed columns have independently computed cache values.
    for idx,x in enumerate(rows):
        row=4+idx;er=row+1
        raw.write_row(row,0,[x['Facture_ID'],x['Client_ID'],x['Segment'],x['Zone']])
        for col,key in [(4,'Date_facture'),(5,'Échéance')]:
            raw.write_datetime(row,col,datetime.fromisoformat(x[key]),raw_date)
        raw.write_number(row,6,money(x['Facturé_cent']),raw_usd)
        raw.write_number(row,7,money(x['Payé_cent']),raw_usd)
        raw.write_formula(row,8,f'=ROUND(G{er}-H{er},2)',raw_usd,money(x['Solde_cent']))
        raw.write_formula(row,9,f'=IF(I{er}>0,MAX(0,Dashboard!$N$6-F{er}),0)',raw_int,x['Retard_j'])
        raw.write_formula(row,10,f'=IF(I{er}=0,"Soldée",IF(F{er}<Dashboard!$N$6,"En retard","Non échue"))',None,x['Statut'])
        raw.write_formula(row,11,f'=IF(I{er}=0,"Soldée",IF(J{er}=0,"Non échu",IF(J{er}<=30,"1–30 j",IF(J{er}<=60,"31–60 j",IF(J{er}<=90,"61–90 j","91+ j")))))',None,x['Tranche'])
        raw.write_formula(row,12,f'=IF(AND(OR(Dashboard!$B$6="Tous",C{er}=Dashboard!$B$6),OR(Dashboard!$H$6="Toutes",D{er}=Dashboard!$H$6)),1,0)',raw_int,1)
    raw.conditional_format(f'K{base}:K{end}',{'type':'text','criteria':'containing','value':'En retard','format':fm(font_color=red,bg_color='#FCE9E5')})
    raw.conditional_format(f'J{base}:J{end}',{'type':'cell','criteria':'>','value':90,'format':fm(font_color=red,bold=True)})
    # Calculation sheet: transparent dynamic aggregation and chart sources.
    calc.hide_gridlines(2);calc.freeze_panes(4,0);calc.set_column('A:A',22);calc.set_column('B:D',20);calc.set_column('F:J',18);calc.set_column('L:M',20);calc.merge_range('A1:M1','02  |  CALCULS & CONTRÔLES',title);calc.merge_range('A2:M2','Sommes conditionnelles sur la base et les sélecteurs du tableau de bord.',sub)
    # use canonical fixed Excel ranges
    R=lambda c:f'Factures!${c}${base}:${c}${end}'
    formulas=[('Facturé',f'=SUMIFS({R("G")},{R("M")},1)','billed_usd',money_num),('Encaissé',f'=SUMIFS({R("H")},{R("M")},1)','paid_usd',money_num),('Solde',f'=SUMIFS({R("I")},{R("M")},1)','balance_usd',money_num),('En retard',f'=SUMIFS({R("I")},{R("M")},1,{R("K")},"En retard")','overdue_usd',money_num),('Taux en retard','=IFERROR(B8/B7,0)','overdue_ratio',ratio_num),('Solde 91+ j',f'=SUMIFS({R("I")},{R("M")},1,{R("L")},"91+ j")','overdue_91plus_usd',money_num),('Taux encaissé','=IFERROR(B6/B5,0)','collection_ratio',ratio_num)]
    calc.write_row('A4',['KPI','Valeur'],raw_head)
    for i,(label,formula,key,f) in enumerate(formulas,4):
        calc.write(i,0,label);calc.write_formula(i,1,formula,f,metrics[key])
    calc.write('A12','Contrôle : facturé − encaissé − solde')
    calc.write_formula('B12','=ROUND(B5-B6-B7,2)',money_num,0)
    calc.write_row('A15',['Tranche','Solde USD','Nb factures'],raw_head)
    for i,obj in enumerate(metrics['aging'],15):
        er=i+1
        calc.write(i,0,obj['bucket'])
        calc.write_formula(i,1,f'=SUMIFS({R("I")},{R("M")},1,{R("L")},A{er})',money_num,obj['balance_usd'])
        calc.write_formula(i,2,f'=COUNTIFS({R("M")},1,{R("L")},A{er})',raw_int,obj['invoices'])
    calc.write('A21','Contrôle : tranches − solde')
    calc.write_formula('B21','=ROUND(SUM(B16:B20)-B7,2)',money_num,0)
    calc.write_row('A24',['Mois facture','Facturé USD','Payé à date USD'],raw_head)
    for i,obj in enumerate(metrics['invoice_vintage'],24):
        month=i-23;er=i+1
        calc.write_datetime(i,0,datetime(2026,month,1),fm(num_format='mmm-yy'))
        for col,field,key in [(1,'G','billed_usd'),(2,'H','paid_usd')]:
            calc.write_formula(i,col,f'=SUMIFS({R(field)},{R("M")},1,{R("E")},">="&A{er},{R("E")},"<"&DATE(YEAR(A{er}),MONTH(A{er})+1,1))',money_num,obj[key])
    calc.write_row('F4',['Client_ID','Solde USD','En retard USD','Retard max j','Rang'],raw_head)
    by_client={x['Client_ID']:[0,0,0] for x in rows}
    for x in rows:
        y=by_client[x['Client_ID']];y[0]+=x['Solde_cent']
        if x['Statut']=='En retard':y[1]+=x['Solde_cent'];y[2]=max(y[2],x['Retard_j'])
    clients=sorted(by_client)
    ranked={k:i+1 for i,k in enumerate(sorted(clients,key=lambda k:(-by_client[k][1],k)))}
    for i,k in enumerate(clients,4):
        er=i+1;y=by_client[k]
        calc.write(i,5,k)
        calc.write_formula(i,6,f'=SUMIFS({R("I")},{R("M")},1,{R("B")},F{er})',money_num,money(y[0]))
        calc.write_formula(i,7,f'=SUMIFS({R("I")},{R("M")},1,{R("B")},F{er},{R("K")},"En retard")',money_num,money(y[1]))
        # A compatible single-cell MAX(IF()) array formula includes the active filter.
        calc.write_array_formula(i,8,i,8,f'=MAX(IF(({R("B")}=F{er})*({R("M")}=1),{R("J")},0))',raw_int,y[2])
        calc.write_formula(i,9,f'=RANK(H{er},$H$5:$H$34,0)+COUNTIF($H$5:H{er},H{er})-1',raw_int,ranked[k])
    # Visualizations backed by dynamic Excel cells.
    def chart_style(ch,title,ytitle):
        ch.set_title({'name':title,'name_font':{'name':'Aptos','size':13,'color':ink,'bold':True}})
        ch.set_chartarea({'border':{'color':line,'width':1},'fill':{'color':white}})
        ch.set_plotarea({'border':{'none':True},'fill':{'color':white}})
        ch.set_y_axis({'name':ytitle,'name_font':{'name':'Aptos','size':9,'color':muted},'num_font':{'name':'Aptos','size':9,'color':muted},'num_format':'#,##0','major_gridlines':{'visible':True,'line':{'color':line}},'min':0,'line':{'none':True}})
        ch.set_x_axis({'num_font':{'name':'Aptos','size':9,'color':ink},'line':{'color':line},'major_tick_mark':'none'})
        ch.set_size({'width':740,'height':321})
    age=w.add_chart({'type':'column'})
    age.add_series({'name':'Solde ouvert','categories':['Calculs',15,0,19,0],'values':['Calculs',15,1,19,1],
                    'categories_data':[a['bucket'] for a in metrics['aging']], 'values_data':[a['balance_usd'] for a in metrics['aging']],
                    'fill':{'color':cyan},'border':{'none':True},'data_labels':{'value':True,'num_format':'#,##0','font':{'size':9,'color':ink}}})
    chart_style(age,'Ancienneté du solde ouvert','USD');age.set_legend({'none':True})
    dash.insert_chart('B13',age,{'x_scale':1,'y_scale':1,'object_position':1})
    trend=w.add_chart({'type':'line'})
    for col,key,name,color in [(1,'billed_usd','Facturé',blue),(2,'paid_usd','Encaissé à date',cyan)]:
        trend.add_series({'name':name,'categories':['Calculs',24,0,35,0],'values':['Calculs',24,col,35,col],
                          'categories_data':[(datetime(2026,m,1)-datetime(1899,12,30)).days for m in range(1,13)],'values_data':[t[key] for t in metrics['invoice_vintage']],
                          'line':{'color':color,'width':2.6},'marker':{'type':'circle','size':4,'fill':{'color':color},'border':{'none':True}}})
    chart_style(trend,'Facturé / payé, par mois d’émission','USD');trend.set_x_axis({'date_axis':True,'num_format':'mmm','num_font':{'name':'Aptos','size':9,'color':ink},'line':{'color':line}});trend.set_legend({'position':'bottom','font':{'size':9,'color':muted}})
    dash.insert_chart('L13',trend,{'x_scale':1,'y_scale':1,'object_position':1})
    # Collection priority table + interpretation with formula-linked cells.
    dash.merge_range('B31:K31','TOP 5 CLIENTS À RELANCER',section)
    dash.merge_range('L31:U31','LECTURE DU RISQUE DE RECOUVREMENT',section)
    for rng,label in [('B32:C32','Rang'),('D32:E32','Client'),('F32:G32','En retard (USD)'),('H32:I32','Solde (USD)'),('J32:K32','Retard max (j)')]:
        dash.merge_range(rng,label,tablehead)
    for i in range(5):
        row=33+i;item=metrics['top5'][i] if i<len(metrics['top5']) else {'client':'—','overdue_usd':0,'balance_usd':0,'max_days_overdue':0}
        dash.merge_range(f'B{row}:C{row}',i+1,no)
        dash.merge_range(f'D{row}:E{row}','',cell);dash.write_formula(f'D{row}',f'=IFERROR(IF(INDEX(Calculs!$H$5:$H$34,MATCH(B{row},Calculs!$J$5:$J$34,0))>0,INDEX(Calculs!$F$5:$F$34,MATCH(B{row},Calculs!$J$5:$J$34,0)),"—"),"—")',cell,item['client'])
        for col,c2,key,calc_col,f in [('F','G','overdue_usd','H',usd),('H','I','balance_usd','G',usd),('J','K','max_days_overdue','I',no)]:
            dash.merge_range(f'{col}{row}:{c2}{row}','',f)
            dash.write_formula(f'{col}{row}',f'=IF(D{row}="—",0,INDEX(Calculs!${calc_col}$5:${calc_col}$34,MATCH(D{row},Calculs!$F$5:$F$34,0)))',f,item[key])
    dash.merge_range('L32:P32','SOLDE > 90 JOURS',tablehead)
    dash.merge_range('Q32:U32','TAUX ENCAISSÉ',tablehead)
    dash.merge_range('L33:P34','',cardvalue);dash.write_formula('L33','=Calculs!B10',cardvalue,metrics['overdue_91plus_usd'])
    dash.merge_range('Q33:U34','',cardpct);dash.write_formula('Q33','=Calculs!B11',cardpct,metrics['collection_ratio'])
    dash.merge_range('L36:U37','Action : prioriser les soldes en retard selon leur montant et leur âge ; vérifier les litiges, les conditions et les encaissements avant toute relance.',foot)
    dash.merge_range('B39:U40','PÉRIMÈTRE — 240 factures fictives, 30 clients codés, 3 segments et 4 zones. Arrêté au 31/12/2026. Factures échues le jour de l’arrêté : non en retard. Montants en USD ; paiements cumulés à cette date, pas un relevé de trésorerie.',foot)
    dash.merge_range('B42:U42','SOURCE : scénario simulé et reproductible (graine 20261225) · Les sélecteurs filtrent tous les indicateurs, graphiques et priorités.',meta)
    dash.set_landscape();dash.set_paper(8);dash.fit_to_pages(1,1);dash.set_margins(0.24,0.24,0.24,0.24);dash.print_area('A1:V43');dash.center_horizontally();dash.set_tab_color(cyan)
    raw.set_tab_color('#8DBBC7');calc.set_tab_color('#72909C');guide.set_tab_color('#7F929B')
    guide.hide_gridlines(2);guide.set_column('A:A',3);guide.set_column('B:B',28);guide.set_column('C:F',25);guide.merge_range('B2:F2','03 | GUIDE DE LECTURE',title);guide.set_row(1,34)
    notes=[
      ('Objectif','Analyser le poste clients au 31 décembre 2026 et prioriser les relances sans confondre facturation, encaissement et solde à recouvrer.'),
      ('Mode d’emploi','Dashboard!B6 (segment) et H6 (zone) : choisissez un filtre dans les listes déroulantes. Tous les KPI, graphiques et rangs se recalculent. L’arrêté est fixe.'),
      ('Solde ouvert','Facturé moins payé. Paiement complet = soldée. Les paiements représentent les montants reçus au plus tard à la date d’arrêté.'),
      ('Retard','Échéance strictement antérieure au 31/12/2026 ET solde positif. Échéance du 31/12 non en retard. Jours = max(0, arrêté − échéance).'),
      ('Taux de retard','Montant en retard / solde ouvert. Ce n’est ni le nombre de factures en retard / factures totales, ni le taux de défaut.'),
      ('Tranches','Non échu = solde positif, 0 jour ; 1–30, 31–60, 61–90, 91+ jours. Chaque facture ouverte appartient à une tranche.'),
      ('Trend','Le graphique par mois d’émission alloue les paiements cumulés à la facture d’origine. Il ne représente pas les flux de trésorerie mensuels.'),
      ('Priorités','Classement par montant en retard décroissant, puis identifiant client en cas d’égalité. Une absence de montant donne un tiret. Retard max = âge maximal des factures ouvertes sélectionnées.'),
      ('Contrôles','Calculs!B12 (facturé − payé − solde), Calculs!B21 (tranches − solde) doivent être nuls, quel que soit le filtre. Les formules incluent une division zéro sûre.'),
      ('Limites','Données synthétiques, sans dates de paiement, litiges, provisions ni scoring de crédit. Ne représente pas un client, une entreprise ou une administration réelle.'),
      ('Reproductibilité','build_dashboard.py et factures.csv. Les colonnes source ont des montants exprimés en cents dans le script ; les résultats sont vérifiés par calcul indépendant.')]
    for i,(a,b) in enumerate(notes,3):
        guide.set_row(i,41)
        guide.write(i,1,a,tablehead)
        guide.merge_range(i,2,i,5,b,fm(text_wrap=True,valign='vcenter',font_color=ink,bg_color=white,bottom=1,bottom_color=line))
    w.close()
    return file

def main():
    rows=generate();metrics=summarize(rows)
    # Ensure exact source-data invariants, integer accounting.
    assert len({x['Facture_ID'] for x in rows})==240
    assert len({x['Client_ID'] for x in rows})==30
    assert all(0<=x['Payé_cent']<=x['Facturé_cent'] for x in rows)
    assert sum(x['Solde_cent'] for x in rows)==sum(x['Facturé_cent']-x['Payé_cent'] for x in rows)
    assert round(sum(x['balance_usd'] for x in metrics['aging']),2)==metrics['balance_usd']
    with (OUT/'factures.csv').open('w',encoding='utf-8',newline='') as f:
        fields=['Facture_ID','Client_ID','Segment','Zone','Date_facture','Échéance','Facturé_USD','Payé_USD']
        writer=csv.DictWriter(f,fieldnames=fields);writer.writeheader()
        for x in rows:writer.writerow({**{k:x[k] for k in fields[:6]},'Facturé_USD':f'{money(x["Facturé_cent"]):.2f}','Payé_USD':f'{money(x["Payé_cent"]):.2f}'})
    report={'case':'Pilotage du poste clients et priorités de recouvrement','data_type':'100% synthetic','snapshot':str(CUTOFF),'seed':SEED,'default_selection':metrics,'all_filter_combinations':[summarize(rows,s,z) for s in ['Tous',*SEGMENTS] for z in ['Toutes',*ZONES]]}
    (OUT/'results.json').write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    file=generate_workbook(rows,metrics)
    print(file); print(json.dumps(metrics,ensure_ascii=False,indent=2))

if __name__=='__main__':main()
