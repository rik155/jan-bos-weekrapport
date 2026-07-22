import json
import traceback
from pathlib import Path
from fastapi import Depends, FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from fastapi import Request
from sqlalchemy.orm import Session
from .database import Base, SessionLocal, engine
from .models import Weekrapport
from .schemas import WeekrapportInput
from .services import create_excel, send_email

Base.metadata.create_all(bind=engine)
app = FastAPI(title='Jan Bos Weekrapport')
app.mount('/static', StaticFiles(directory='app/static'), name='static')
templates = Jinja2Templates(directory='app/templates')


def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

@app.get('/')
def home(request: Request):
    return templates.TemplateResponse('index.html', {'request': request})

@app.get('/health')
def health():
    return {'status': 'ok'}

@app.post('/api/weekrapporten')
def submit(data: WeekrapportInput, db: Session = Depends(get_db)):
    try:
        path = create_excel(data)
        record = Weekrapport(
            opdrachtgever=data.opdrachtgever,
            opdrachtnummer=data.opdrachtnummer,
            object=data.object,
            weeknummer=data.weeknummer,
            datum=data.datum,
            voorman=data.voorman,
            betreft=', '.join(data.betreft),
            materiaal=data.materiaal,
            werknemers_json=json.dumps([w.model_dump() for w in data.werknemers]),
            uren_vorige_week=str(data.uren_vorige_week),
            opmerkingen=data.opmerkingen,
            excel_pad=str(path),
        )
        db.add(record); db.commit(); db.refresh(record)
        send_email(path, data)
        return {'ok': True, 'id': record.id, 'bestandsnaam': path.name}
    except Exception as exc:
        print(f'WEEKRAPPORT FOUT: {type(exc).__name__}: {exc}', flush=True)
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=f'Verzenden mislukt: {type(exc).__name__}: {exc}') from exc

@app.get('/api/weekrapporten/{rapport_id}/download')
def download(rapport_id: int, db: Session = Depends(get_db)):
    record = db.get(Weekrapport, rapport_id)
    if not record or not Path(record.excel_pad).exists():
        raise HTTPException(status_code=404, detail='Weekrapport niet gevonden')
    return FileResponse(record.excel_pad, filename=Path(record.excel_pad).name)
