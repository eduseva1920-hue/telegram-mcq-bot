"""
models.mcq_batch — MCQ Import Batch Tracking
==============================================
Every paste or file upload creates one ``MCQImportBatch`` row.  The
linked ``MCQQuestion`` rows hold the individual parsed questions.

Statuses: ``parsed`` → ``approved`` → ``posted`` → ``archived``
"""

from datetime import datetime, timezone

from models import db


class MCQImportBatch(db.Model):
    """A single import operation (text paste, .txt upload, or .docx upload)."""

    __tablename__ = "mcq_import_batches"

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    source_type = db.Column(
        db.String(20), nullable=False
    )  # paste / txt_upload / docx_upload
    source_filename = db.Column(db.String(255), nullable=True)
    raw_input = db.Column(db.Text, nullable=True)  # full original text (audit)
    total_parsed = db.Column(db.Integer, default=0)
    total_valid = db.Column(db.Integer, default=0)
    total_invalid = db.Column(db.Integer, default=0)
    status = db.Column(
        db.String(20), default="parsed"
    )  # parsed / approved / posted / archived
    institute_id = db.Column(db.String(50), nullable=True)
    created_at = db.Column(
        db.DateTime, nullable=False, default=lambda: datetime.now(timezone.utc)
    )
    updated_at = db.Column(
        db.DateTime,
        nullable=False,
        default=lambda: datetime.now(timezone.utc),
        onupdate=lambda: datetime.now(timezone.utc),
    )

    # ── Relationships ──────────────────────────────────────────
    questions = db.relationship(
        "MCQQuestion",
        back_populates="batch",
        lazy="dynamic",
        cascade="all, delete-orphan",
    )

    def to_dict(self):
        """Serialise to a plain dict.

        Note: ``raw_input`` is intentionally omitted because it can be
        very large.  Access it explicitly when needed for audit views.
        """
        return {
            "id": self.id,
            "source_type": self.source_type,
            "source_filename": self.source_filename,
            "total_parsed": self.total_parsed,
            "total_valid": self.total_valid,
            "total_invalid": self.total_invalid,
            "status": self.status,
            "institute_id": self.institute_id,
            "created_at": (
                self.created_at.isoformat() if self.created_at else None
            ),
            "updated_at": (
                self.updated_at.isoformat() if self.updated_at else None
            ),
        }

    def __repr__(self):
        return (
            f"<MCQImportBatch id={self.id} "
            f"type={self.source_type!r} status={self.status!r} "
            f"parsed={self.total_parsed}>"
        )
