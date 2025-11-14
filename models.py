from sqlalchemy import Column, String, Date
import uuid
from db import Base
from sqlalchemy.dialects.postgresql import UUID

class SportRecord(Base):
    __tablename__ = "records"

    id = Column(UUID(as_uuid=True), primary_key=True, default=uuid.uuid4)
    sport = Column(String, nullable=False)
    athlete = Column(String, nullable=False)
    unit = Column(String)
    record = Column(String)
    record_date = Column(Date)