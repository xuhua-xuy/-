import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
state=json.loads(Path('work/cnipa_human_state.json').read_text(encoding='utf-8'))
headers=['机构简称','机构代码','机构名称','机构状态','机构性质','成立年限','专利代理师总数','信用等级','姓名','执业备案号','执业年限','资格证号','备注']
out=Path('outputs/CNIPA_agency_people_collection_corrected.xlsx')
wb=Workbook(); ws=wb.active; ws.title='Results'; ws.append(headers)
for row in state['rows']:
    ws.append([row.get(h,'') for h in headers])
fill=PatternFill('solid', fgColor='1F4E78'); font=Font(color='FFFFFF', bold=True); thin=Side(style='thin', color='D9E2F3')
for cell in ws[1]: cell.fill=fill; cell.font=font; cell.alignment=Alignment(horizontal='center', vertical='center')
for row in ws.iter_rows():
    for cell in row:
        cell.border=Border(left=thin,right=thin,top=thin,bottom=thin); cell.alignment=Alignment(vertical='center')
for i,w in enumerate([14,12,42,18,14,12,16,14,12,18,12,16,34],1): ws.column_dimensions[get_column_letter(i)].width=w
ws.freeze_panes='A2'; ws.auto_filter.ref=ws.dimensions
wb.save(out)
print(out.resolve())
print('rows', len(state['rows']))
