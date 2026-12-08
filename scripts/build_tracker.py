"""Build portable audit trackers from the supplied workbook and audit schemas."""
from pathlib import Path
from datetime import datetime
import csv
import json
import openpyxl as xl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.workbook.properties import CalcProperties
from openpyxl.utils import get_column_letter as L

ROOT = Path(__file__).resolve().parents[1]
CAP = 5000
END = CAP + 1
schema = json.loads((ROOT/'config'/'form_schema.json').read_text(encoding='utf-8'))
old = json.loads((ROOT/'data'/'processed'/'bihar_audit_records.json').read_text(encoding='utf-8'))
RAW = list(old['columns']) + ['asset_gps', 'surveyor_name']
HELPERS = ['_asset', '_date', '_timestamp', '_surveyor', '_gp', '_block', '_type',
           '_sample', '_submission', '_latest', '_photo', '_gps', '_review', '_minutes']
COLS = RAW + HELPERS
COL = {n:L(i+1) for i,n in enumerate(COLS)}
PALETTE = ['E3EDF8','E4F0E5','FCEBD9','EEE5F5','F9E3E7','E0F1EE','FFF3CD','E7EAF5']
INK='354052'
line = Side(style='thin',color='D7DDE5')
TYPES = ['irrigation_canal_or_micro_irrigation','water_conservation_harvesting',
         'water_body_renovation','drought_proofing_or_plantation','road_rural_connectivity',
         'rural_sanitation','individual_beneficiary_work']
with (ROOT/'data/raw/odisha/odisha_assets_prefill.csv').open(encoding='utf-8-sig',newline='') as f:
    SAMPLE=list(csv.DictReader(f))
if len(SAMPLE)>CAP or len({x['assetid_key'] for x in SAMPLE})!=len(SAMPLE):
    raise ValueError('Assignment sample exceeds capacity or has duplicate asset IDs.')
for row in SAMPLE:
    if not all(row[k].strip() for k in ['assetid_key','block','gram_panchayat','asset_code']):
        raise ValueError('Assignment sample has missing IDs or grouping fields.')
    if row['gp_role'] not in ['main','buffer'] or row['asset_role'] not in ['main','buffer']:
        raise ValueError('Unknown sample role; review the assignment mapping.')
PANEL_TYPES=TYPES

def q(v): return '"'+str(v).replace('"','""')+'"'
def ref(n,r): return f'{COL[n]}{r}'
def rng(n): return f'data!${COL[n]}$2:${COL[n]}${END}'
def count(pairs): return 'COUNTIFS('+','.join(f'{rng(n)},{v}' for n,v in pairs)+')'

def put(s,r,c,v,fill=None,bold=False,fmt=None):
    x=s.cell(r,c,v); x.font=Font(name='Calibri',size=11,color=INK,bold=bold)
    x.alignment=Alignment(vertical='center',horizontal='left' if c<3 else 'center',wrap_text=True)
    x.border=Border(left=line,right=line,top=line,bottom=line)
    if fill:x.fill=PatternFill('solid',fgColor=fill)
    if fmt:x.number_format=fmt
    return x

def merge(s,a,b,c,d,v,fill):
    s.merge_cells(start_row=a,start_column=b,end_row=c,end_column=d)
    put(s,a,b,v,fill,True)

def init_sheet(w,name,template=None):
    s=w.create_sheet(name)
    if template:
        for k,v in template.column_dimensions.items():
            s.column_dimensions[k].width=v.width
    s.sheet_view.showGridLines=False
    s.sheet_properties.pageSetUpPr.fitToPage=True
    s.page_setup.orientation='landscape';s.page_setup.paperSize=s.PAPERSIZE_A3
    s.page_setup.fitToWidth=1;s.page_setup.fitToHeight=0
    s.sheet_properties.tabColor=PALETTE[len(w.worksheets)%len(PALETTE)]
    return s

PROGRESS = [
 ('Submissions','Submission records (deduplicated KEY)',[('_submission','1')],'submission'),
 ('Submissions','Latest submitted assets',[('_latest','1')],'latest'),
 ('Submissions','Assigned assets / target',None,'target'),
 ('Submissions','Coverage of assigned assets',None,'coverage'),
 ('Existence','Exists',[('asset_exists','1')],'latest'),
 ('Existence','Does not exist',[('asset_exists','2')],'latest'),
 ('Existence','Cannot determine',[('asset_exists','-998')],'latest'),
 ('Existence','Existence not recorded',[('asset_exists','""')],'latest'),
 ('Location','At MIS location',[('asset_present_mis','1')],'latest'),
 ('Location','Not at MIS location',[('asset_present_mis','2')],'latest'),
 ('Construction','Fully constructed',[('asset_completed','1')],'latest'),
 ('Construction','Partly constructed',[('asset_completed','2')],'latest'),
 ('Construction','Abandoned',[('asset_completed','3')],'latest'),
 ('Functionality','Fully functional',[('asset_functional','1')],'latest'),
 ('Functionality','Partly functional',[('asset_functional','2')],'latest'),
 ('Functionality','Not functional',[('asset_functional','3')],'latest'),
 ('Evidence / QA','Existing assets: photo missing',[('asset_exists','1'),('_photo','0')],'latest'),
 ('Evidence / QA','Existing assets: GPS missing',[('asset_exists','1'),('_gps','0')],'latest'),
 ('Evidence / QA','Review required',[('_review','1')],'latest'),
 ('Evidence / QA','Low enumerator confidence',[('enumerator_confidence','3')],'latest'),
]
FINDINGS = [
 ('Audit findings','Latest submitted assets',[('_latest','1')],'latest'),
 ('Work type','New construction',[('asset_work_type','1')],'latest'),
 ('Work type','Repair / improvement',[('asset_work_type','2')],'latest'),
 ('Quality','Good construction',[('construction_quality','1')],'latest'),
 ('Quality','Fair construction',[('construction_quality','2')],'latest'),
 ('Quality','Poor construction',[('construction_quality','3')],'latest'),
 ('Access','Easily accessible',[('asset_access','1')],'latest'),
 ('Access','Accessible with difficulty',[('asset_access','2')],'latest'),
 ('Access','Not accessible',[('asset_access','3')],'latest'),
 ('Access','Surveyor access difficulty',[('asset_access','4')],'latest'),
 ('Control','Individual / household controlled',[('individual_control','1')],'latest'),
 ('Water','Water storage assets',[('water_asset','1')],'latest'),
 ('Water','Water currently present',[('water_asset','1'),('water_present','1')],'latest'),
 ('Water','Water transport assets',[('transport_asset','1')],'latest'),
 ('Water','Flow fully possible',[('transport_asset','1'),('water_flow_possible','1')],'latest'),
 ('Wells','Well assets',[('is_well','1')],'latest'),
 ('Wells','Usable wells',[('is_well','1'),('well_usable','3')],'latest'),
 ('Plantations','Plantation assets',[('is_plantation','1')],'latest'),
 ('Plantations','Most plants surviving',[('is_plantation','1'),('plantation_survival','1')],'latest'),
 ('Confidence','Could not speak with anyone',[('respondent_confidence','4')],'latest'),
]

def target(pairs):
    # Target denominator is an explicit assignment roster, never an inferred survey count.
    mapping={'_type':'D','_sample':'E','_gp':'C','_block':'B'}
    args=['\'Asset List\'!$A$2:$A$5001','"<>"',"'Asset List'!$AB$2:$AB$5001",'1']
    for n,v in pairs:
        if n in mapping: args += [f"'Asset List'!${mapping[n]}$2:${mapping[n]}$5001",v]
    expr='COUNTIFS('+','.join(args)+')'
    return f'IF({expr}=0,"",{expr})'

def assigned(pairs):
    # Unique latest submitted assets that also occur in the assignment list.
    return count([('_latest','1')]+pairs+[('_assigned','1')])

def dashboard(w,name,metrics,template,gp_table=False):
    s=init_sheet(w,name,template);s.freeze_panes='C6'
    s.column_dimensions['A'].width=17;s.column_dimensions['B'].width=29
    last_col=2+5*(len(PANEL_TYPES)+1)
    for c in range(3,last_col+1):s.column_dimensions[L(c)].width=11
    merge(s,1,1,4,2,'Asset audit\n'+('Progress' if metrics is PROGRESS else 'Findings')+'\nLatest submission per asset',PALETTE[0])
    merge(s,1,3,1,last_col,name+' | '+w['SurveyCTO_lookup_sheet']['B2'].value,PALETTE[0])
    s.row_dimensions[1].height=30
    for i in range(len(PANEL_TYPES)+1):
        c=3+i*5; fill=PALETTE[i%len(PALETTE)]
        value='Overall' if i==0 else f"=SurveyCTO_lookup_sheet!G{i+1}"
        merge(s,2,c,3,c+4,value,fill)
        merge(s,4,c,4,c+1,'Main sample',fill);merge(s,4,c+2,4,c+3,'Buffer sample',fill)
        put(s,4,c+4,'All assets',fill,True)
        for j,v in enumerate(['Count','%','Count','%','Count']):put(s,5,c+j,v,fill,True)
        typepairs=[] if i==0 else [('_type',f'{L(c)}$2')]
        for r,(section,label,criteria,kind) in enumerate(metrics,6):
            if i==0:put(s,r,1,section,PALETTE[0]);put(s,r,2,label,PALETTE[0])
            s.row_dimensions[r].height=33
            for offset,status in [(0,'1'),(2,'2'),(4,None)]:
                cp=typepairs+([] if status is None else [('_sample',status)])
                base=[('_submission','1')] if kind=='submission' else [('_latest','1')]
                criteria0=[] if criteria is None else [(n,v) for n,v in criteria if n not in ['_latest','_submission']]
                x=target(cp) if kind=='target' else count(base+cp+criteria0)
                if kind=='coverage':x=f'IFERROR({assigned(cp)}/({target(cp)}),"")'
                put(s,r,c+offset,'='+x,fill,fmt='0.0%' if kind=='coverage' else '0')
                if offset<4:
                    den=count([('_latest','1')]+cp)
                    put(s,r,c+offset+1,'='+f'IFERROR({L(c+offset)}{r}/{den},"")' if kind not in ['coverage','target'] else None,fill,fmt='0.0%')
    merge(s,27,1,28,last_col,'Counts = latest submitted assets, except submission records. % = share of submitted assets within each panel. Targets use active GP scope (lookup B4). Main / buffer distinguish asset roles (status 1 / 2); GP role is a separate assignment field. Coverage counts only active assigned IDs.',PALETTE[0])
    s.row_dimensions[27].height=30;s.row_dimensions[28].height=22
    if gp_table:
        merge(s,31,1,31,26,'Progress by Block and Gram Panchayat | Includes unvisited GPs in Asset List',PALETTE[1])
        headers=['Block','Gram Panchayat','Assigned','Submitted assets','Assigned visited','Coverage','Main','Buffer','Exists','Does not exist','Cannot determine','At MIS','Not at MIS','Fully built','Partly built','Abandoned','Fully functional','Partly functional','Not functional','Poor quality','Photo missing*','GPS missing*','Review','Water storage','Wells','Plantations']
        for j,h in enumerate(headers,1):put(s,33,j,h,PALETTE[1],True)
        s.row_dimensions[33].height=45
        for r in range(34,234):
            lr=r-32
            put(s,r,1,f'=IF(SurveyCTO_lookup_sheet!A{lr}="","",SurveyCTO_lookup_sheet!B{lr})')
            put(s,r,2,f'=IF(SurveyCTO_lookup_sheet!A{lr}="","",SurveyCTO_lookup_sheet!A{lr})')
            pairs=[('_gp',f'$B{r}'),('_block',f'$A{r}')]
            exprs=[target(pairs),count([('_latest','1')]+pairs),assigned(pairs),f'IFERROR(E{r}/C{r},"")']
            crits=[[('_sample','1')],[('_sample','2')],[('asset_exists','1')],[('asset_exists','2')],[('asset_exists','-998')],[('asset_present_mis','1')],[('asset_present_mis','2')],[('asset_completed','1')],[('asset_completed','2')],[('asset_completed','3')],[('asset_functional','1')],[('asset_functional','2')],[('asset_functional','3')],[('construction_quality','3')],[('asset_exists','1'),('_photo','0')],[('asset_exists','1'),('_gps','0')],[('_review','1')],[('water_asset','1')],[('is_well','1')],[('is_plantation','1')]]
            exprs += [count([('_latest','1')]+pairs+c) for c in crits]
            for c,e in enumerate(exprs,3):put(s,r,c,f'=IF($B{r}="","",{e})',PALETTE[1] if r%2==0 else None,fmt='0.0%' if c==6 else '0')
        s.auto_filter.ref='A33:Z233'
        s.conditional_formatting.add('F34:F233',CellIsRule(operator='greaterThanOrEqual',formula=['1'],fill=PatternFill('solid',fgColor='DDEEDB')))
    s.print_title_rows='1:5';s.print_options.horizontalCentered=True
    s.print_area=f'A1:{L(last_col)}{233 if gp_table else 28}'
    return s

def productivity(w,name,qa,template):
    s=init_sheet(w,name,template);s.freeze_panes='C4'
    s.column_dimensions['A'].width=7;s.column_dimensions['B'].width=29
    for c in range(3,27):s.column_dimensions[L(c)].width=12
    merge(s,1,1,3,2,'Surveyor / device\n'+('Evidence and review flags' if qa else 'Submitted audit records'),PALETTE[0])
    merge(s,1,3,1,26,name+' | Reference date: latest survey date (editable in lookup sheet)',PALETTE[0])
    merge(s,2,3,2,5,'Average of 7 calendar days',PALETTE[0])
    labels=['Submissions','Photo missing*','Review flags'] if qa else ['Submissions','Exists','Does not exist']
    for c in [3,6,9,12,15,18,21,24]:
        if c>3:
            merge(s,2,c,2,c+2,f"=SurveyCTO_lookup_sheet!$B$3-{(c-6)//3}",PALETTE[(c//3)%8])
            s.cell(2,c).number_format='ddd, dd mmm'
        for j,label in enumerate(labels):put(s,3,c+j,label,PALETTE[(c//3)%8],True)
    for r in range(4,104):
        put(s,r,1,r-3)
        put(s,r,2,f'=IF(SurveyCTO_lookup_sheet!D{r-2}="","",SurveyCTO_lookup_sheet!D{r-2})')
        for c in range(3,6):
            cols=','.join(f'{L(cc)}{r}' for cc in range(c+3,27,3))
            put(s,r,c,f'=IF($B{r}="","",AVERAGE({cols}))',PALETTE[0],fmt='0.0')
        for c in range(6,27):
            dc=6+((c-6)//3)*3; j=(c-6)%3
            pairs=[('_submission','1'),('_surveyor',f'$B{r}'),('_date',f'{L(dc)}$2')]
            if j==1:pairs += [('asset_exists','1'),('_photo','0')] if qa else [('asset_exists','1')]
            if j==2:pairs += [('_review','1')] if qa else [('asset_exists','2')]
            put(s,r,c,f'=IF($B{r}="","",{count(pairs)})',PALETTE[(dc//3)%8],fmt='0')
        s.row_dimensions[r].height=29
    merge(s,106,1,108,26,'Submission counts deduplicate KEY, but count repeat visits with new KEYs. Identity uses surveyor_name when supplied; otherwise the Surveyor roster mapping; otherwise device ID. Shared devices cannot identify individual surveyors without a row-level name. *Missing photo applies only when asset_exists = 1. A review flag is a screening prompt, not a failed audit.',PALETTE[0])
    s.print_title_rows='1:3';s.print_area='A1:Z108'

def build(example=False):
    global PANEL_TYPES
    PANEL_TYPES=TYPES if example else sorted({x['asset_code'] for x in SAMPLE})
    template=xl.load_workbook(ROOT/'templates'/'ww_main_survey_tracker.xlsx')
    w=xl.Workbook();w.remove(w.active)
    data=init_sheet(w,'data'); roster=init_sheet(w,'Asset List'); lookup=init_sheet(w,'SurveyCTO_lookup_sheet')
    # Additional helper: assignment membership, calculated without a macro or external link.
    global COLS,COL
    if '_assigned' not in COLS:COLS += ['_assigned'];COL={n:L(i+1) for i,n in enumerate(COLS)}
    data.freeze_panes='C2';data.auto_filter.ref=f'A1:{L(len(COLS))}{END}'
    data.row_dimensions[1].height=55
    labels={r.get('name','').lower():r.get('label','') for r in schema['survey']}
    for c,n in enumerate(COLS,1):
        cell=put(data,1,c,n,PALETTE[1] if n.startswith('_') else PALETTE[0],True)
        data.column_dimensions[L(c)].width=22
        cell.comment=Comment(labels.get(n,old['columns'].get(n,'')) or ('Calculated tracker field. Do not paste over this column.' if n.startswith('_') else 'SurveyCTO export field. Paste values matching this header.'),'Tracker')
    if example:
        for r,row in enumerate(old['rows'],2):
            for c,n in enumerate(RAW,1):
                v=row.get(n)
                if v is not None:
                    if n in ['submissiondate','starttime','endtime']:
                        try:v=datetime.fromisoformat(v.replace('Z',''))
                        except (ValueError,AttributeError):pass
                    data.cell(r,c,v)
    # Date parser accepts Excel serials, ISO dates, and SurveyCTO-style text dates.
    for r in range(2,END+1):
        a=lambda n:ref(n,r)
        key=a('key'); asset=a('asset_id'); dd=a('survey_date_scto'); ts=a('submissiondate')
        gps=a('asset_gps')
        parse=lambda x:f'IF(ISNUMBER({x}),{x},IFERROR(VALUE({x}),IFERROR(DATEVALUE(LEFT({x},10))+IFERROR(TIMEVALUE(MID({x},12,8)),0),0)))'
        fs={
          '_asset':f'IF({asset}="","",TRIM({asset}&""))',
          '_date':f'IF({dd}="","",IFERROR(INT({parse(dd)}),0))',
          '_timestamp':f'IF({key}="","",{parse(ts)})',
          '_surveyor':f'IF({key}="","",IF({a("surveyor_name")}<>"",{a("surveyor_name")},IFERROR(VLOOKUP({a("deviceid")},SurveyCTO_lookup_sheet!$J$2:$K$101,2,FALSE),{a("deviceid")})))',
          '_gp':f'IF({a("curr_gp")}="","",TRIM({a("curr_gp")}&""))',
          '_block':f'IF({a("curr_block")}="","",TRIM({a("curr_block")}&""))',
          '_type':f'IF({a("asset_type")}="","",TRIM({a("asset_type")}&""))',
          '_sample':f'IF({a("asset_status")}="","",IFERROR(VALUE({a("asset_status")}),0))',
          '_submission':f'IF({key}="",0,IF(COUNTIF({COL["key"]}{r}:${COL["key"]}${END},{key})=1,1,0))',
          '_latest':f'IF(OR({a("_asset")}="",{a("_submission")}=0),0,IF(COUNTIFS({rng("_asset")},{a("_asset")},{rng("_timestamp")},">"&{a("_timestamp")})+COUNTIFS({COL["_asset"]}{r}:${COL["_asset"]}${END},{a("_asset")},{COL["_timestamp"]}{r}:${COL["_timestamp"]}${END},{a("_timestamp")})=1,1,0))',
          '_photo':f'IF({key}="",0,IF({a("asset_photo")}<>"",1,0))',
          '_gps':f'IF({key}="",0,IF(OR(AND(ISNUMBER({a("asset_gpslatitude")}),ISNUMBER({a("asset_gpslongitude")}),ABS({a("asset_gpslatitude")})<=90,ABS({a("asset_gpslongitude")})<=180),AND({gps}<>"",ISNUMBER(SEARCH(" ",{gps})))),1,0))',
          '_review':f'IF({key}="",0,IF(OR({a("_asset")}="",{a("_gp")}="",{a("_block")}="",{a("_type")}="",{a("asset_exists")}="",{a("enumerator_confidence")}=3,AND({a("asset_exists")}=1,OR({a("_photo")}=0,{a("_gps")}=0)),{a("_date")}<=0,{a("_timestamp")}<=0,AND({a("_sample")}<>1,{a("_sample")}<>2)),1,0))',
          '_minutes':f'IF(OR({a("starttime")}="",{a("endtime")}=""),"",IFERROR(({parse(a("endtime"))}-{parse(a("starttime"))})*1440,""))',
          '_assigned':f'IF({a("_asset")}="",0,IF(COUNTIFS(\'Asset List\'!$A$2:$A$5001,{a("_asset")},\'Asset List\'!$AB$2:$AB$5001,1)>0,1,0))'
        }
        for n,f in fs.items():data.cell(r,COLS.index(n)+1,'='+f)
    # Mark helper columns visibly; do not rely on protection surviving a Sheets conversion.
    for n in COLS[len(RAW):]:data.column_dimensions[COL[n]].hidden=True
    for n in ['asset_id','asset_id2','key','deviceid']:data.column_dimensions[COL[n]].width=28
    data.conditional_formatting.add(f'{COL["asset_exists"]}2:{COL["asset_exists"]}{END}',CellIsRule(operator='equal',formula=['2'],fill=PatternFill('solid',fgColor='F9E3E7')))
    assignment_headers=['asset_id','block','gram_panchayat','asset_type','asset_status','assigned_surveyor','assignment_note',
                        'asset_class','district','gp_role','asset_role','period','workcode','assetname','latitude','longitude',
                        'gp_order_in_block','buffer_order_block','order_in_gp','slot','category','subcategory','fy','photo_date',
                        'image_path1','photo_2_older','group_no','active','submitted','last_survey_date','audit_status']
    for j,h in enumerate(assignment_headers,1):put(roster,1,j,h,PALETTE[1] if j<28 else PALETTE[0],True)
    for c in range(1,len(assignment_headers)+1):roster.column_dimensions[L(c)].width=24
    roster.row_dimensions[1].height=38
    roster.freeze_panes='D2';roster.auto_filter.ref='A1:AE5001'
    if not example:
        for r,row in enumerate(SAMPLE,2):
            values=[row['assetid_key'],row['block'],row['gram_panchayat'],row['asset_code'],1 if row['asset_role']=='main' else 2,'','',
                    row['asset_class4'],row['district'],row['gp_role'],row['asset_role'],row['period'],row['workcode'],row['assetname']]
            values += [float(row[n]) if row[n].strip() else None for n in ['latitude','longitude']]
            values += [int(row[n]) if row[n].strip() else None for n in ['gp_order_in_block','buffer_order_block','order_in_gp']]
            values += [row[n] for n in ['slot','category','subcategory','fy','photo_date','image_path1','photo_2_older','group_no']]
            for c,v in enumerate(values,1):put(roster,r,c,v,PALETTE[1] if row['gp_role']=='main' else PALETTE[2])
            roster.cell(r,1).number_format='@'
    for r in range(2,END+1):
        roster.cell(r,28,f'=IF(A{r}="","",IF(OR(SurveyCTO_lookup_sheet!$B$4="all",J{r}=SurveyCTO_lookup_sheet!$B$4),1,0))')
        roster.cell(r,29,f'=IF(A{r}="","",{count([("_asset",f"A{r}"),("_latest","1")])})')
        roster.cell(r,30,f'=IF(OR(A{r}="",AC{r}=0),"",SUMIFS({rng("_date")},{rng("_asset")},A{r},{rng("_latest")},1))').number_format='dd mmm yyyy'
        review=count([('_asset',f'A{r}'),('_latest','1'),('_review','1')])
        roster.cell(r,31,f'=IF(A{r}="","",IF(AC{r}=0,"Not visited",IF({review}>0,"Review","Submitted")))')
    dv=DataValidation(type='list',formula1='"1,2"');dv.errorTitle='Use numeric sample codes';dv.error='1 = main; 2 = buffer';dv.showErrorMessage=True;roster.add_data_validation(dv);dv.add('E2:E5001')
    roster.conditional_formatting.add('A2:A5001',FormulaRule(formula=['AND(A2<>"",COUNTIF($A$2:$A$5001,A2)>1)'],fill=PatternFill('solid',fgColor='F9E3E7')))
    roster['A1'].comment=Comment('One row per sampled asset, imported from odisha_assets_prefill.csv for Odisha. Asset role sets status 1/2; GP role is stored separately. Active GP scope is set in lookup B4. Duplicate IDs must be resolved before reading coverage.','Tracker')
    # Lookup sheet doubles as instructions and a transparent settings area.
    put(lookup,1,1,'GP (automatic)',PALETTE[0],True);put(lookup,1,2,'Block / settings',PALETTE[0],True)
    # Settings are placed away from automatic lookup tables.
    lookup['B2']='Bihar example' if example else 'Odisha';lookup['B3']=f'=IF(MAX({rng("_date")})=0,TODAY(),MAX({rng("_date")}))';lookup['B3'].number_format='dd mmm yyyy'
    settings=json.loads((ROOT/'config'/'tracker_settings.json').read_text())
    lookup['B4']='all' if example else settings['odisha_gp_scope']
    lookup['B4'].comment=Comment('GP scope for targets: main, buffer, or all. Asset main/buffer role remains separate. Submitted findings still include every received record.','Tracker')
    scope_validation=DataValidation(type='list',formula1='"main,buffer,all"');lookup.add_data_validation(scope_validation);scope_validation.add('B4')
    # GP output block belongs in A/B from row 6; reserved settings rows 2:3.
    put(lookup,1,4,'Surveyor / device (automatic)',PALETTE[0],True)
    put(lookup,1,7,'Asset type panels (editable)',PALETTE[2],True)
    for r,v in enumerate(PANEL_TYPES,2):lookup.cell(r,7,v)
    put(lookup,1,10,'Device ID (optional roster)',PALETTE[1],True);put(lookup,1,11,'Surveyor name',PALETTE[1],True)
    put(lookup,1,13,'Read before use',PALETTE[2],True)
    instructions=[
      'B2: project label. B3: reporting date, defaults to latest survey date; replace with =TODAY() for live field monitoring.',
      'Start with Odisha_Asset_Audit_Tracker.xlsx. The Bihar example contains the 53 historical submissions only.',
      f'Paste VALUES into data, matching the raw headers A:{L(len(RAW))}. Capacity: {CAP:,} rows. Keep header names/order and hidden helper formulas.',
      'Use numeric SurveyCTO response codes, not labels. IDs and KEY should be text. PII has not been added.',
      'Use prepare_audit_data.py to align a SurveyCTO CSV/XLSX/DTA export to the raw headers before pasting. It lowercases headers and preserves ID strings.',
      'For replacement downloads, clear old RAW data rows first; then paste the full export from A2. Do not leave old records below a shorter replacement.',
      'KEY is required for submitted audit counts. Duplicate KEYs keep the last row. A repeat visit with a new KEY is another submission.',
      'Asset counts/findings keep the latest submissiondate per asset_id. Ties keep the last row. Blank asset IDs do not count as assets; see QA totals.',
      'asset_completed = physical construction status. This form has no audit-completion indicator; a submission is not certified audit completion.',
      'asset_status 1 = completed (main sample); 2 = completed_buffer (buffer). Never infer audit completion from these codes.',
      'Odisha Asset List contains all 1,289 sample assets. B4 chooses active GP scope: main, buffer, all. Main GP and main asset are separate roles; columns J and K preserve both.',
      'Targets count assignment rows. Coverage = latest submitted assigned IDs / assigned assets. Fix duplicate roster IDs highlighted pink before reading coverage.',
      'The GP list includes data and Asset List. Up to 200 block/GP combinations, 100 surveyors/devices; increase formulas if these limits are exceeded.',
      'The Odisha dashboards include all ten sample asset codes, using the same grouped count/percentage layout. Lookup G2:G11 controls their labels; Bihar retains its original seven types.',
      'Daily productivity uses survey_date_scto, not upload date. All seven calendar days, including zero-work days, enter the weekly average.',
      'The form has no surveyor field. Optional raw surveyor_name takes precedence; otherwise J:K maps device IDs to names, otherwise the device ID is displayed.',
      'Review flags: missing asset ID, GP, block, type, existence, date, submission timestamp, invalid sample code, low enumerator confidence, or photo/GPS missing for an existing asset.',
      'QA evidence is presence only: a populated photo filename/link and valid coordinate pair or a populated GPS string do not establish evidence authenticity.',
      'Percent columns in type panels use all latest submitted assets within that sample/type as denominator. Module metrics are not conditional module completion rates.',
      'Blank percent = no denominator; zero = a defined count of zero. Main + buffer can differ from Overall if sample codes are missing/invalid; those rows are flagged.',
      'Import into Google Drive, open with Google Sheets, then File > Save as Google Sheets. Standard formulas only; no macros, pivots, external links, or frozen fallback counts.',
      'Google import guidance: https://support.google.com/docs/answer/9331167 ; functions: https://support.google.com/docs/table/25273/',
      'Original source files are unchanged. The raw data sheet contains no added respondent identifiers.'
    ]
    for r,t in enumerate(instructions,2):put(lookup,r,13,t);lookup.row_dimensions[r].height=44
    for c,width in [('A',32),('B',28),('D',30),('G',48),('J',27),('K',28),('M',110)]:lookup.column_dimensions[c].width=width
    # A combined GP source accommodates unvisited roster GPs; use a composite block/GP key.
    put(lookup,1,15,'GP source key (automatic)',PALETTE[0],True)
    for r in range(2,END+1):
        # These formulas are on the lookup sheet; explicitly qualify data references.
        lookup.cell(r,15,f'=IF(data!{ref("_gp",r)}="","",data!{ref("_block",r)}&" | "&data!{ref("_gp",r)})')
        lookup.cell(r+CAP,15,f'=IF(\'Asset List\'!C{r}="","",\'Asset List\'!B{r}&" | "&\'Asset List\'!C{r})')
    # Unique lists use INDEX/MATCH/COUNTIF to avoid platform-specific UNIQUE wrappers.
    lookup['Q1']='GP composite (automatic)'
    for r in range(2,202):
        source=f'$O$2:$O${CAP*2+1}'
        lookup.cell(r,17,f'=IFERROR(INDEX({source},MATCH(0,INDEX(COUNTIF($Q$1:Q{r-1},{source})+({source}=""),0),0)),"")')
        # A/B rows 6 onward leave room for project/date settings.
        out=r+4
        lookup.cell(out,1,f'=IF(Q{r}="","",MID(Q{r},FIND(" | ",Q{r})+3,500))')
        lookup.cell(out,2,f'=IF(Q{r}="","",LEFT(Q{r},FIND(" | ",Q{r})-1))')
    for r in range(2,102):
        source=rng('_surveyor')
        lookup.cell(r,4,f'=IFERROR(INDEX({source},MATCH(0,INDEX(COUNTIF($D$1:D{r-1},{source})+({source}=""),0),0)),"")')
    lookup.column_dimensions['O'].hidden=True;lookup.column_dimensions['Q'].hidden=True
    lookup.freeze_panes='A2'
    # Headline data-quality counts include rows that cannot enter the asset dashboards.
    put(lookup,27,13,'Data quality checks',PALETTE[2],True)
    checks=[('Unique submitted records',count([('_submission','1')])),('Latest submitted assets',count([('_latest','1')])),('Submissions missing asset ID',count([('_submission','1'),('_asset','""')])),('Submitted records needing review',count([('_submission','1'),('_review','1')])),('Raw nonempty KEY rows',f'COUNTIF({rng("key")},"<>")'),('Rows with asset ID but no KEY',count([('asset_id','"<>"'),('key','""')])),('Latest assets missing/invalid sample',f'{count([("_latest","1")])}-{count([("_latest","1"),("_sample","1")])}-{count([("_latest","1"),("_sample","2")])}')]
    for r,(label,e) in enumerate(checks,28):put(lookup,r,13,label);put(lookup,r,14,'='+e,PALETTE[2])
    dashboard(w,'Audit Progress by Type',PROGRESS,template.worksheets[1])
    dashboard(w,'Audit Progress by GP',PROGRESS,template.worksheets[2],True)
    productivity(w,'Surveyor Productivity',False,template.worksheets[3])
    dashboard(w,'Asset Findings by Type',FINDINGS,template.worksheets[4])
    dashboard(w,'Asset Findings by GP',FINDINGS,template.worksheets[5],True)
    productivity(w,'Surveyor QA',True,template.worksheets[6])
    # Correct GP lookup row offset in table formulas.
    for sn in ['Audit Progress by GP','Asset Findings by GP']:
        for r in range(34,234):
            lr=r-28
            for c,lc in [(1,'B'),(2,'A')]:w[sn].cell(r,c,f'=IF(SurveyCTO_lookup_sheet!A{lr}="","",SurveyCTO_lookup_sheet!{lc}{lr})')
    order=['data','Audit Progress by Type','Audit Progress by GP','Surveyor Productivity','Asset Findings by Type','Asset Findings by GP','Surveyor QA','Asset List','SurveyCTO_lookup_sheet']
    w._sheets=[w[n] for n in order]
    w.calculation=CalcProperties(calcId=191029,fullCalcOnLoad=True)
    w.active=1
    (ROOT/'output').mkdir(exist_ok=True)
    dest=ROOT/'output'/('Bihar_Asset_Audit_Example.xlsx' if example else 'Odisha_Asset_Audit_Tracker.xlsx')
    w.save(dest);print(dest)

if __name__=='__main__':
    build(False);build(True)
