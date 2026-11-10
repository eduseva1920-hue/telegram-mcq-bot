"""
models.mcq_question — Individual MCQ Question
===============================================
Each row is one parsed MCQ linked to its ``MCQImportBatch``.

``correct_answer`` is the human-readable letter (A/B/C/D).
``correct_option_id`` is the zero-based index (0/1/2/3) required by
the Telegram ``sendPoll`` API ``correct_option_id`` parameter.
"""

from datetime import datetime, timezone

from models import db


class MCQQuestion(db.Model):
    """A single MCQ question parsed from an import batch."""

    __tablename__ = "mcq_questions"

    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    batch_id = db.Column(
        db.Integer,
        db.ForeignKey("mcq_import_batches.id"),
        nullable=False,
    )
    sequence_no = db.Column(db.Integer, nullable=False)
    question_text = db.Column(db.Text, nullable=False)
    reference = db.Column(db.Text, nullable=True)
    option_a = db.Column(db.Text, nullable=False)
    option_b = db.Column(db.Text, nullable=False)
    option_c = db.Column(db.Text, nullable=False)
    option_d = db.Column(db.Text, nullable=False)
    correct_answer = db.Column(
        db.String(1), nullable=False
    )  # A / B / C / D
    correct_option_id = db.Column(
        db.Integer, nullable=False
    )  # 0 / 1 / 2 / 3
    validation_status = db.Column(
        db.String(20), default="valid"
    )  # valid / invalid / warning
    validation_errors = db.Column(
        db.Text, nullable=True
    )  # JSON string of errors
    is_approved = db.Column(db.Boolean, default=False)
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
    batch = db.relationship("MCQImportBatch", back_populates="questions")

    def to_dict(self):
        """Serialise to a plain dict suitable for JSON responses."""
        return {
            "id": self.id,
            "batch_id": self.batch_id,
            "sequence_no": self.sequence_no,
            "question_text": self.question_text,
            "reference": self.reference,
            "option_a": self.option_a,
            "option_b": self.option_b,
            "option_c": self.option_c,
            "option_d": self.option_d,
            "correct_answer": self.correct_answer,
            "correct_option_id": self.correct_option_id,
            "validation_status": self.validation_status,
            "validation_errors": self.validation_errors,
            "is_approved": self.is_approved,
            "created_at": (
                self.created_at.isoformat() if self.created_at else None
            ),
            "updated_at": (
                self.updated_at.isoformat() if self.updated_at else None
            ),
        }

    def __repr__(self):
        return (
            f"<MCQQuestion id={self.id} seq={self.sequence_no} "
            f"answer={self.correct_answer!r} "
            f"status={self.validation_status!r}>"
        )
