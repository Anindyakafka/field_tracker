import openpyxl,json
for name in ['Odisha_Asset_Audit_Tracker.xlsx','Bihar_Asset_Audit_Example.xlsx']:
 w=openpyxl.load_workbook('output/'+name,data_only=True,read_only=True)
 errs=[]
 for s in w:
  for row in s:
   for c in row:
    if c.data_type=='e':errs.append((s.title,c.coordinate,c.value))
 print(name,'ERRORS',len(errs),errs[:8])
 print('PROGRESS',[(r,w['Audit Progress by Type'].cell(r,2).value,w['Audit Progress by Type'].cell(r,7).value) for r in range(6,26)])
 print('GP',list(w['Audit Progress by GP'].iter_rows(min_row=34,max_row=37,max_col=6,values_only=True)))
 print('lookup',[w['SurveyCTO_lookup_sheet'].cell(r,14).value for r in range(28,35)])
