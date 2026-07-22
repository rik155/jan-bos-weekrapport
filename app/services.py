import base64, io, re
from datetime import datetime
from pathlib import Path
from email.message import EmailMessage
import smtplib
import socket
import time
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



def send_email(path: Path, data: WeekrapportInput) -> bool:
    """Verstuur het weekrapport via dezelfde SMTP-instellingen als de Glaszetter-app."""
    if not settings.smtp_host.strip():
        raise RuntimeError("SMTP_HOST ontbreekt in Render Environment")
    if not settings.smtp_username.strip():
        raise RuntimeError("SMTP_USERNAME ontbreekt in Render Environment")
    if not settings.smtp_password:
        raise RuntimeError("SMTP_PASSWORD ontbreekt in Render Environment")

    recipient = settings.default_export_email.strip()
    if not recipient:
        raise RuntimeError("DEFAULT_EXPORT_EMAIL ontbreekt in Render Environment")

    sender = settings.smtp_username.strip()
    msg = EmailMessage()
    msg["Subject"] = f"Weekrapport week {data.weeknummer} - {data.opdrachtgever}"
    msg["From"] = sender
    msg["To"] = recipient
    msg.set_content(
        "Nieuw weekrapport.\n\n"
        f"Opdrachtgever: {data.opdrachtgever}\n"
        f"Object: {data.object}\n"
        f"Weeknummer: {data.weeknummer}\n"
        f"Voorman: {data.voorman}\n\n"
        "Het Excel-weekrapport is bijgevoegd."
    )
    msg.add_attachment(
        path.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=path.name,
    )

    last_error: Exception | None = None
    for attempt in range(1, 3):
        try:
            print(
                f"SMTP poging {attempt}: verbinden met {settings.smtp_host}:{settings.smtp_port} "
                f"van={sender} naar={recipient} bestand={path.name}",
                flush=True,
            )
            with smtplib.SMTP(settings.smtp_host, settings.smtp_port, timeout=90) as smtp:
                smtp.ehlo()
                print("SMTP verbonden", flush=True)
                if settings.smtp_use_tls:
                    smtp.starttls()
                    smtp.ehlo()
                    print("SMTP TLS actief", flush=True)
                smtp.login(settings.smtp_username, settings.smtp_password)
                print("SMTP login gelukt", flush=True)
                smtp.send_message(msg)
                print("SMTP bevestigd: bericht geaccepteerd door mailserver", flush=True)
            return True
        except (TimeoutError, socket.timeout, smtplib.SMTPException, OSError) as exc:
            last_error = exc
            print(f"SMTP poging {attempt} mislukt: {type(exc).__name__}: {exc}", flush=True)
            if attempt < 2:
                time.sleep(3)

    raise RuntimeError(f"SMTP verzenden mislukt na 2 pogingen: {last_error}")
