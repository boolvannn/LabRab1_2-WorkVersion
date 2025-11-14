from pydantic import BaseModel
from typing import Optional
from uuid import UUID
from datetime import date

class RecordBase(BaseModel):
    sport: str
    athlete: str
    unit: Optional[str] = None
    record: Optional[str] = None
    record_date: Optional[date] = None

class RecordCreate(RecordBase):
    pass

class RecordUpdate(RecordBase):
    id: UUID

class Record(RecordBase):
    id: UUID

    class Config:
        from_attributes = True

