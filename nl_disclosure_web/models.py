from __future__ import annotations

from datetime import datetime

from sqlalchemy import Column, DateTime, Integer, String, Text, ForeignKey
from sqlalchemy.orm import relationship

from db import Base


class Job(Base):
    __tablename__ = "jobs"

    id = Column(Integer, primary_key=True, index=True)
    kind = Column(String(32), default="extract")
    status = Column(String(24), default="queued")
    fiscal_year = Column(String(16))
    quarter = Column(String(32))
    scope = Column(String(24))
    selected_nl = Column(String(16))
    base_path = Column(Text)
    output_path = Column(Text)
    error_message = Column(Text)
    created_at = Column(DateTime, default=datetime.utcnow)
    updated_at = Column(DateTime, default=datetime.utcnow)

    items = relationship("JobItem", back_populates="job", cascade="all, delete-orphan")


class JobItem(Base):
    __tablename__ = "job_items"

    id = Column(Integer, primary_key=True, index=True)
    job_id = Column(Integer, ForeignKey("jobs.id"))
    nl_code = Column(String(16))
    status = Column(String(24), default="queued")
    output_path = Column(Text)
    details_json = Column(Text)
    error_message = Column(Text)

    job = relationship("Job", back_populates="items")
