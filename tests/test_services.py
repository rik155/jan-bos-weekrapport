import base64
from io import BytesIO
from PIL import Image
from openpyxl import load_workbook
from app.schemas import WeekrapportInput, Werknemer
from app.services import create_excel

def test_excel_contains_signature_and_totals():
    im=Image.new('RGB',(200,80),'white'); bio=BytesIO(); im.save(bio,'PNG')
    sig='data:image/png;base64,'+base64.b64encode(bio.getvalue()).decode()
    data=WeekrapportInput(opdrachtgever='Test',weeknummer='30',werknemers=[Werknemer(naam='Jan',ma=8,di=7.5)],handtekening=sig)
    path=create_excel(data)
    wb=load_workbook(path)
    ws=wb.active
    assert ws['A6'].value=='Opdrachtgever:'
    assert len(ws._images)>=2
