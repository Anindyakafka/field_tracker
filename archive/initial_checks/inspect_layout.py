import openpyxl
w=openpyxl.load_workbook('ww_main_survey_tracker.xlsx',read_only=False)
for s in list(w)[1:]:
 print(s.title,'merges',s.merged_cells,'freeze',s.freeze_panes)
 for row in s.iter_rows(max_row=5):
  print([(c.coordinate,str(c.value)[:70] if c.data_type!='f' else '=FORMULA') for c in row if c.value is not None])
 print('Widths',[(k,v.width) for k,v in s.column_dimensions.items()][:15])
