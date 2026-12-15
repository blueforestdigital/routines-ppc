import json, os, sys
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
S=os.path.dirname(os.path.abspath(__file__))
o=json.load(open(f'{S}/flagged.json'))
REPORT_DATE='2026-12-15'; RANGE='Dec 8–14, 2026'
TABS=[('ASRV','ASRV'),('Griffin','Griffin Funding'),('Velo','Velo Property Solutions'),('Sunrise','Sunrise Yacht Products'),('TriActive','TriActiveUSA'),('LEARN','LEARN Behavioral'),('Eurolog','Eurolog Packing Group'),('Spotlight','Spotlight.Vegas'),('CQC','Custom Quality Covers'),('EcoPeaCo CA','EcoPeaCo Canada'),('EcoPeaCo US','EcoPeaCo USA'),('GoGather','GoGather'),('RCM','Renewable Credit Management'),('Ripco','Ripco Products'),('We Buy','We Buy Exotics')]
NODATA={'Velo':'No data returned — skipping (account 135-061-8133 is not connected in Windsor.ai)',
        'CQC':'No data returned — skipping (Windsor.ai returned 0 search-term rows; account is paused)',
        'RCM':'No data returned — skipping (Windsor.ai returned 0 search-term rows and no spend for the period)'}
FILL={'ELIMINATE':('C00000','FFFFFF'),'CONSIDER':('FFFF00','000000'),'COMPETITOR':('ED7D31','FFFFFF')}
COLS=['Category','Search Term','Matched Campaigns','Impressions','Clicks','Spend','Conversions','Conv. Value','Reason']
W=[14,42,46,12,9,12,12,13,95]
wb=Workbook(); wb.remove(wb.active); summary={}
for key,name in TABS:
    ws=wb.create_sheet(key)
    ws.merge_cells('A1:I1'); ws['A1']=f'{name} — Negative Keyword Report | Last 7 Days: {RANGE}'
    ws['A1'].font=Font(bold=True,size=13); ws['A1'].alignment=Alignment(horizontal='left')
    v=o.get(key,{'total':0,'flagged':[]}); fl=v['flagged']
    n={c:sum(1 for r in fl if r['category']==c) for c in FILL}
    summary[key]=dict(name=name,total=v['total'],nodata=key in NODATA,**n)
    for i,(m,val) in enumerate([('Total Search Terms Analyzed',v['total']),('Terms to Eliminate',n['ELIMINATE']),('Terms to Consider',n['CONSIDER']),('Competitor Terms',n['COMPETITOR'])]):
        ws.cell(3+i,1,m).font=Font(bold=True); ws.cell(3+i,2,val).alignment=Alignment(horizontal='left')
    if key in NODATA: ws['A7']=NODATA[key]; ws['A7'].font=Font(italic=True)
    elif not fl: ws['A7']='No terms flagged this week.'; ws['A7'].font=Font(italic=True)
    for c,h in enumerate(COLS,1):
        cell=ws.cell(8,c,h); cell.font=Font(bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='2E4057')
    for i,r in enumerate(fl):
        row=9+i
        vals=[r['category'],r['search_term'],r['campaigns'],r['impressions'],r['clicks'],round(r['spend'],2),round(r['conversions'],2),round(r['conversion_value'],2),r['reason']]
        for c,x in enumerate(vals,1): ws.cell(row,c,x)
        bg,fg=FILL[r['category']]; ws.cell(row,1).fill=PatternFill('solid',fgColor=bg); ws.cell(row,1).font=Font(bold=True,color=fg)
        ws.cell(row,6).number_format='$#,##0.00'; ws.cell(row,8).number_format='$#,##0.00'
    for c,w in enumerate(W,1): ws.column_dimensions[chr(64+c)].width=w
    ws.freeze_panes='A9'
out=sys.argv[1]; wb.save(out); json.dump(summary,open(f'{S}/summary.json','w'),indent=1)
for k,v in summary.items(): print(k,v)
