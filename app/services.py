import base64, io, re
from datetime import datetime
from pathlib import Path
import requests
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image
from .config import settings
from .schemas import WeekrapportInput

DATA_DIR = Path('data/generated')
DATA_DIR.mkdir(parents=True, exist_ok=True)
THIN = Side(style='thin', color='808080')
BORDER = Border(bottom=THIN)


def _safe(value: str) -> str:
    value = re.sub(r'[^A-Za-z0-9_-]+', '_', value.strip())
    return value[:60] or 'weekrapport'


def decode_signature(data_url: str) -> bytes:
    if ',' not in data_url:
        raise ValueError('Ongeldige handtekening')
    return base64.b64decode(data_url.split(',', 1)[1])


def create_excel(data: WeekrapportInput) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Weekrapport'
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_margins.left = .25
    ws.page_margins.right = .25

    widths = [24, 11, 11, 11, 11, 11, 11, 13]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    logo = Path('app/static/images/jan-bos-logo.png')
    if logo.exists():
        img = XLImage(str(logo)); img.width = 250; img.height = 105
        ws.add_image(img, 'A1')
    ws.merge_cells('E1:H2')
    ws['E1'] = 'Weekrapport'
    ws['E1'].font = Font(size=24, bold=True)
    ws['E1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells('E3:H3'); ws['E3'] = '024 - 388 6392'
    ws.merge_cells('E4:H4'); ws['E4'] = 'info@janbosschilderwerken.nl'
    for c in ('E3','E4'): ws[c].alignment = Alignment(horizontal='center')
    ws.row_dimensions[1].height = 34; ws.row_dimensions[2].height = 34

    fields = [
        ('Opdrachtgever:', data.opdrachtgever, 'Weeknr. / datum:', f'{data.weeknummer} / {data.datum}'),
        ('Opdrachtnummer:', data.opdrachtnummer, 'Voorman:', data.voorman),
        ('Object:', data.object, '', ''),
    ]
    row = 6
    for l1,v1,l2,v2 in fields:
        ws[f'A{row}']=l1; ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=4); ws[f'B{row}']=v1
        ws[f'E{row}']=l2; ws.merge_cells(start_row=row,start_column=6,end_row=row,end_column=8); ws[f'F{row}']=v2
        for col in range(1,9): ws.cell(row,col).border=BORDER
        row += 1

    row += 1
    ws[f'A{row}']='Betreft:'; ws[f'A{row}'].font=Font(bold=True)
    ws.merge_cells(start_row=row,start_column=2,end_row=row,end_column=8)
    ws[f'B{row}']=' / '.join(data.betreft)
    for col in range(1,9): ws.cell(row,col).border=BORDER
    row += 2
    ws[f'A{row}']='Materiaal:'; ws[f'A{row}'].font=Font(bold=True)
    row += 1
    start_material=row
    ws.merge_cells(start_row=row,start_column=1,end_row=row+7,end_column=8)
    ws.cell(row,1).value=data.materiaal
    ws.cell(row,1).alignment=Alignment(wrap_text=True, vertical='top')
    for rr in range(row,row+8):
        for cc in range(1,9): ws.cell(rr,cc).border=BORDER
    row += 9

    headers=['Werknemer','Ma','Di','Wo','Do','Vr','Za','Totaal']
    for col,h in enumerate(headers,1):
        ws.cell(row,col).value=h; ws.cell(row,col).font=Font(bold=True); ws.cell(row,col).alignment=Alignment(horizontal='center')
        ws.cell(row,col).border=BORDER
    row += 1
    first_emp=row
    for emp in data.werknemers or []:
        vals=[emp.naam,emp.ma,emp.di,emp.wo,emp.do,emp.vr,emp.za]
        for col,val in enumerate(vals,1): ws.cell(row,col).value=val
        ws.cell(row,8).value=f'=SUM(B{row}:G{row})'
        for col in range(1,9): ws.cell(row,col).border=BORDER
        row += 1
    while row < first_emp + 7:
        ws.cell(row,8).value=f'=SUM(B{row}:G{row})'
        for col in range(1,9): ws.cell(row,col).border=BORDER
        row += 1

    total_this=sum(e.ma+e.di+e.wo+e.do+e.vr+e.za for e in data.werknemers)
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=2); ws.cell(row,1).value=f'Uren vorige week: {data.uren_vorige_week:g}'
    ws.merge_cells(start_row=row,start_column=3,end_row=row,end_column=5); ws.cell(row,3).value=f'Uren deze week: {total_this:g}'
    ws.merge_cells(start_row=row,start_column=6,end_row=row,end_column=8); ws.cell(row,6).value=f'Uren totaal: {data.uren_vorige_week+total_this:g}'
    for col in range(1,9): ws.cell(row,col).border=BORDER
    row += 1
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=5); ws.cell(row,1).value='Opmerking / meerwerk:'
    ws.merge_cells(start_row=row,start_column=6,end_row=row,end_column=8); ws.cell(row,6).value='Handtekening'
    ws.cell(row,6).alignment=Alignment(horizontal='center'); row += 1
    ws.merge_cells(start_row=row,start_column=1,end_row=row+4,end_column=5); ws.cell(row,1).value=data.opmerkingen; ws.cell(row,1).alignment=Alignment(wrap_text=True,vertical='top')
    ws.merge_cells(start_row=row,start_column=6,end_row=row+4,end_column=8)
    for rr in range(row,row+5):
        for cc in range(1,9): ws.cell(rr,cc).border=BORDER

    sig_bytes=decode_signature(data.handtekening)
    sig_path=DATA_DIR/f'sig_{datetime.now().strftime("%Y%m%d%H%M%S%f")}.png'
    Image.open(io.BytesIO(sig_bytes)).convert('RGBA').save(sig_path)
    sig=XLImage(str(sig_path)); sig.width=210; sig.height=75
    ws.add_image(sig, f'F{row}')

    for rr in range(1,row+5):
        for cc in range(1,9):
            ws.cell(rr,cc).font = ws.cell(rr,cc).font.copy(name='Arial', size=11)
    filename=f"Weekrapport_{_safe(data.opdrachtgever)}_week_{_safe(data.weeknummer)}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    path=DATA_DIR/filename
    wb.save(path)
    sig_path.unlink(missing_ok=True)
    return path


def send_email(path: Path, data: WeekrapportInput) -> None:
    if not settings.brevo_api_key:
        return
    encoded=base64.b64encode(path.read_bytes()).decode('ascii')
    payload={
        'sender': {'name': settings.mail_from_name, 'email': settings.mail_from},
        'to': [{'email': settings.mail_to}],
        'subject': f'Weekrapport week {data.weeknummer} - {data.opdrachtgever}',
        'htmlContent': f'<p>Nieuw weekrapport van <b>{data.opdrachtgever}</b>.</p><p>Object: {data.object}<br>Voorman: {data.voorman}</p>',
        'attachment': [{'content': encoded, 'name': path.name}],
    }
    response=requests.post('https://api.brevo.com/v3/smtp/email',headers={'api-key':settings.brevo_api_key,'content-type':'application/json'},json=payload,timeout=30)
    response.raise_for_status()
