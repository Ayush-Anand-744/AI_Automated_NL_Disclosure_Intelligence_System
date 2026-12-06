"""create jobs tables

Revision ID: 0001_create_jobs_tables
Revises:
Create Date: 2026-05-20 00:00:00.000000
"""
from __future__ import annotations

from alembic import op
import sqlalchemy as sa

revision = "0001_create_jobs_tables"
down_revision = None
branch_labels = None
depends_on = None


def upgrade() -> None:
    op.create_table(
        "jobs",
        sa.Column("id", sa.Integer(), primary_key=True),
        sa.Column("kind", sa.String(length=32), nullable=True),
        sa.Column("status", sa.String(length=24), nullable=True),
        sa.Column("fiscal_year", sa.String(length=16), nullable=True),
        sa.Column("quarter", sa.String(length=8), nullable=True),
        sa.Column("scope", sa.String(length=24), nullable=True),
        sa.Column("selected_nl", sa.String(length=16), nullable=True),
        sa.Column("base_path", sa.Text(), nullable=True),
        sa.Column("output_path", sa.Text(), nullable=True),
        sa.Column("error_message", sa.Text(), nullable=True),
        sa.Column("created_at", sa.DateTime(), nullable=True),
        sa.Column("updated_at", sa.DateTime(), nullable=True),
    )
    op.create_index("ix_jobs_id", "jobs", ["id"], unique=False)

    op.create_table(
        "job_items",
        sa.Column("id", sa.Integer(), primary_key=True),
        sa.Column("job_id", sa.Integer(), sa.ForeignKey("jobs.id")),
        sa.Column("nl_code", sa.String(length=16), nullable=True),
        sa.Column("status", sa.String(length=24), nullable=True),
        sa.Column("output_path", sa.Text(), nullable=True),
        sa.Column("details_json", sa.Text(), nullable=True),
        sa.Column("error_message", sa.Text(), nullable=True),
    )
    op.create_index("ix_job_items_id", "job_items", ["id"], unique=False)


def downgrade() -> None:
    op.drop_index("ix_job_items_id", table_name="job_items")
    op.drop_table("job_items")
    op.drop_index("ix_jobs_id", table_name="jobs")
    op.drop_table("jobs")
