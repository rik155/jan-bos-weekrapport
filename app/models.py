from datetime import datetime
from sqlalchemy import DateTime, Integer, String, Text
from sqlalchemy.orm import Mapped, mapped_column
from .database import Base

class Weekrapport(Base):
    __tablename__ = "weekrapporten"
    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    opdrachtgever: Mapped[str] = mapped_column(String(200))
    opdrachtnummer: Mapped[str] = mapped_column(String(100), default="")
    object: Mapped[str] = mapped_column(String(200), default="")
    weeknummer: Mapped[str] = mapped_column(String(20), default="")
    datum: Mapped[str] = mapped_column(String(20), default="")
    voorman: Mapped[str] = mapped_column(String(150), default="")
    betreft: Mapped[str] = mapped_column(Text, default="")
    materiaal: Mapped[str] = mapped_column(Text, default="")
    werknemers_json: Mapped[str] = mapped_column(Text, default="[]")
    uren_vorige_week: Mapped[str] = mapped_column(String(30), default="0")
    opmerkingen: Mapped[str] = mapped_column(Text, default="")
    excel_pad: Mapped[str] = mapped_column(String(300), default="")
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
