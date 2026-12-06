from __future__ import annotations

from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker, declarative_base

from config import DATABASE_URL


def _build_engine_url() -> str:
    if DATABASE_URL:
        return DATABASE_URL
    # Local fallback for development only.
    return "sqlite:///nl_disclosure_local.db"


engine = create_engine(_build_engine_url(), future=True)
SessionLocal = sessionmaker(bind=engine, autocommit=False, autoflush=False, future=True)
Base = declarative_base()
