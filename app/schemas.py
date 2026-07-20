from pydantic import BaseModel, Field

class Werknemer(BaseModel):
    naam: str
    ma: float = 0
    di: float = 0
    wo: float = 0
    do: float = 0
    vr: float = 0
    za: float = 0

class WeekrapportInput(BaseModel):
    opdrachtgever: str = Field(min_length=1)
    opdrachtnummer: str = ""
    object: str = ""
    weeknummer: str = ""
    datum: str = ""
    voorman: str = ""
    betreft: list[str] = []
    materiaal: str = ""
    werknemers: list[Werknemer] = []
    uren_vorige_week: float = 0
    opmerkingen: str = ""
    handtekening: str = Field(min_length=20)
