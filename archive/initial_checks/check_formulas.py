import openpyxl,collections
w=openpyxl.load_workbook('output/Odisha_Asset_Audit_Tracker.xlsx',read_only=True)
seen=set()
for s in w:
 for row in s:
  for c in row:
   if c.data_type=='f':
    f=c.value; depth=0;instr=False
    for t in f:
     if t=='"': instr=not instr
     if not instr:
      if t=='(':depth+=1
      if t==')':depth-=1
    if depth or instr:
     sig=(s.title,c.column)
     if sig not in seen:print(s.title,c.coordinate,depth,f);seen.add(sig)
print('done')
